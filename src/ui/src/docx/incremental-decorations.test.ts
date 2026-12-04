// @vitest-environment jsdom
import { readFile } from 'node:fs/promises';
import { describe, expect, it, vi } from 'vitest';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState } from 'prosemirror-state';
import { DecorationSet, EditorView } from 'prosemirror-view';
import {
	createDocument,
	loadDocx,
	type DocumentModel,
	type ReviewDisplayMode,
} from 'ooxml-core/docx';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';
import {
	decorationPlugins as plugins,
	expectFullPassResult,
	layoutFixtures as fixtures,
	textblockStarts,
} from './__fixtures__/decoration-check';

/** Types, deletes, pastes, undoes and redoes in every paragraph, checking each step. */
function exerciseEdits(model: DocumentModel, mode: () => ReviewDisplayMode = () => 'all') {
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [...plugins(model, mode), history()],
		}),
	});
	try {
		const check = () => expectFullPassResult(view.state, model, mode);
		check();
		for (const index of textblockStarts(view.state.doc).keys()) {
			const start = textblockStarts(view.state.doc)[index]!;
			const block = view.state.doc.resolve(start).parent;
			// Typing at the start, a repeated character, and in the middle of the text.
			view.dispatch(view.state.tr.insertText('a', start));
			check();
			view.dispatch(view.state.tr.insertText('a', start));
			check();
			const middle = start + Math.floor(block.content.size / 2) + 2;
			view.dispatch(view.state.tr.insertText('mid', middle));
			check();
			// Backspace, then a pasted run of formatted text.
			view.dispatch(view.state.tr.delete(start, start + 1));
			check();
			const bold = schema.marks.bold;
			const pasted = bold ? schema.text('pasted', [bold.create()]) : schema.text('pasted');
			view.dispatch(view.state.tr.insert(start + 1, pasted));
			check();
			undo(view.state, view.dispatch);
			check();
			redo(view.state, view.dispatch);
			check();
			undo(view.state, view.dispatch);
			check();
		}
		// A paragraph split leaves later edits correct.
		const first = textblockStarts(view.state.doc)[0]!;
		view.dispatch(view.state.tr.split(first + 1));
		check();
		view.dispatch(view.state.tr.insertText('after split', first + 3));
		check();
		undo(view.state, view.dispatch);
		check();
	} finally {
		view.destroy();
	}
}

describe('incremental decorations', () => {
	it('rebuild no set and visit no other paragraph when text is typed in one', () => {
		const model: DocumentModel = {
			...createDocument(),
			blocks: Array.from({ length: 40 }, (_, index) => ({
				type: 'paragraph' as const,
				id: `p${index}`,
				runs: [{ text: `Paragraph ${index}` }, { text: ' bold', bold: true }],
			})),
		};
		const state = EditorState.create({
			doc: modelToDoc(model),
			plugins: plugins(model, () => 'all'),
		});
		for (const plugin of state.plugins) plugin.props.decorations!.call(plugin, state);
		const create = vi.spyOn(DecorationSet, 'create');
		const untouched = vi.spyOn(state.doc.child(30), 'forEach');
		try {
			const typed = state.apply(state.tr.insertText('x', 3));
			for (const plugin of typed.plugins) plugin.props.decorations!.call(plugin, typed);
			expect(create).not.toHaveBeenCalled();
			expect(untouched).not.toHaveBeenCalled();
			expectFullPassResult(typed, model, () => 'all');
		} finally {
			create.mockRestore();
			untouched.mockRestore();
		}
	});

	it('match a full pass after edits in numbered paragraphs and at a section break', async () => {
		const { model } = await loadDocx(
			await readFile(`${fixtures}/issue-355-numbered-section-break-nextpage.docx`),
		);
		exerciseEdits(model);
	});

	it('match a full pass after edits in table cells with a table style', async () => {
		const { model } = await loadDocx(
			await readFile(`${fixtures}/issue-353-table-style-precedence.docx`),
		);
		exerciseEdits(model);
	});

	it('match a full pass after edits in small capitals and scaled text', async () => {
		for (const name of ['issue-392-small-caps-spaces', 'issue-348-character-scale-zero-control']) {
			const { model } = await loadDocx(await readFile(`${fixtures}/${name}.docx`));
			exerciseEdits(model);
		}
	});

	it('match a full pass after edits beside tracked changes in every display mode', () => {
		const model: DocumentModel = {
			...createDocument(),
			blocks: [
				{
					type: 'paragraph',
					id: 'a',
					runs: [
						{ text: 'Kept ' },
						{ text: 'added', revision: { id: 'i', kind: 'insert', author: 'Ada' } },
						{ text: 'removed', revision: { id: 'd', kind: 'delete', author: 'Ada' } },
						{ text: ' end' },
					],
				},
				{ type: 'paragraph', id: 'b', runs: [{ text: 'Plain paragraph' }] },
			],
		};
		for (const mode of ['all', 'final', 'original', 'simple'] as const)
			exerciseEdits(model, () => mode);
	});
});
