// @vitest-environment jsdom
import { readFile } from 'node:fs/promises';
import { describe, expect, it, vi } from 'vitest';
import { joinBackward, joinForward } from 'prosemirror-commands';
import { history, redo, undo } from 'prosemirror-history';
import { Fragment, Slice } from 'prosemirror-model';
import { EditorState, TextSelection, type Command, type Transaction } from 'prosemirror-state';
import { DecorationSet, EditorView } from 'prosemirror-view';
import {
	createDocument,
	loadDocx,
	type DocumentModel,
	type ReviewDisplayMode,
} from 'ooxml-core/docx';
import { assignMissingParagraphIds, modelToDoc } from './model-adapter';
import { schema } from './schema';
import {
	decorationPlugins,
	expectFullPassResult,
	layoutFixtures,
	textblockStarts,
} from './__fixtures__/decoration-check';

/**
 * Splits, joins, pastes and deletes paragraphs next to every textblock, with undo and redo,
 * comparing every plugin with a full pass after each step (with duplicate paragraph ids, as a
 * split leaves them, and after the editor gives the new paragraph its own id).
 */
function exerciseStructure(model: DocumentModel, mode: () => ReviewDisplayMode = () => 'all') {
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [...decorationPlugins(model, mode), history({ newGroupDelay: 0 })],
		}),
	});
	let step = '';
	const check = () => expectFullPassResult(view.state, model, mode, step);
	const apply = (what: string, transaction: Transaction) => {
		step = what;
		view.dispatch(transaction);
		check();
		const repair = assignMissingParagraphIds(view.state);
		if (repair) {
			view.dispatch(repair.setMeta('addToHistory', false));
			check();
		}
	};
	const run = (what: string, at: number, command: Command) => {
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
		step = what;
		const before = view.state.doc;
		command(view.state, (tr) => apply(what, tr));
		return view.state.doc !== before;
	};
	const history3 = (what: string) => {
		step = `undo ${what}`;
		undo(view.state, view.dispatch);
		check();
		step = `redo ${what}`;
		redo(view.state, view.dispatch);
		check();
		step = `undo again ${what}`;
		undo(view.state, view.dispatch);
		check();
	};
	const pasted = () =>
		['First pasted', 'Second pasted'].map((text) =>
			schema.node('paragraph', null, [schema.text(text)]),
		);
	try {
		check();
		const count = textblockStarts(view.state.doc).length;
		for (let index = 0; index < count; index++) {
			const start = () => textblockStarts(view.state.doc)[index]!;
			const parent = () => view.state.doc.resolve(start()).parent;
			const middle = () => start() + (parent().content.size >> 1);
			const at = `block ${index}`;
			apply(`split ${at}`, view.state.tr.split(middle()));
			apply(`type after split ${at}`, view.state.tr.insertText('typed', middle()));
			history3(`split ${at}`);
			if (run(`backspace join ${at}`, start(), joinBackward)) history3(`backspace join ${at}`);
			const end = start() + parent().content.size;
			if (run(`delete join ${at}`, end, joinForward)) history3(`delete join ${at}`);
			apply(
				`paste paragraphs ${at}`,
				view.state.tr.replace(middle(), middle(), new Slice(Fragment.from(pasted()), 1, 1)),
			);
			history3(`paste paragraphs ${at}`);
			const next = textblockStarts(view.state.doc)[index + 1];
			if (next !== undefined && view.state.doc.resolve(next).depth === 1) {
				apply(`delete across ${at}`, view.state.tr.delete(middle(), next + 1));
				history3(`delete across ${at}`);
			}
			// A copy of the paragraph before it (a new numbered item renumbers the rest of its list).
			const $start = view.state.doc.resolve(start());
			const copy = $start.parent.copy($start.parent.content);
			apply(`insert copy ${at}`, view.state.tr.insert($start.before(), copy));
			history3(`insert copy ${at}`);
			apply(`delete paragraph ${at}`, view.state.tr.delete($start.before(), $start.after()));
			history3(`delete paragraph ${at}`);
		}
	} finally {
		view.destroy();
	}
}

const load = async (name: string) =>
	(await loadDocx(await readFile(`${layoutFixtures}/${name}.docx`))).model;

describe('decorations after paragraph splits, joins and pastes', () => {
	it('build no set from the whole document and redraw no other paragraph on a split', () => {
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
			plugins: decorationPlugins(model, () => 'all'),
		});
		for (const plugin of state.plugins) plugin.props.decorations!.call(plugin, state);
		const create = vi.spyOn(DecorationSet, 'create');
		const untouched = vi.spyOn(state.doc.child(30), 'forEach');
		try {
			const split = state.apply(state.tr.split(5));
			for (const plugin of split.plugins) plugin.props.decorations!.call(plugin, split);
			const joined = split.apply(split.tr.join(5 + 1));
			for (const plugin of joined.plugins) plugin.props.decorations!.call(plugin, joined);
			expect(create).not.toHaveBeenCalled();
			expect(untouched).not.toHaveBeenCalled();
			expectFullPassResult(split, model, () => 'all');
			expectFullPassResult(joined, model, () => 'all');
		} finally {
			create.mockRestore();
			untouched.mockRestore();
		}
	});

	it('match a full pass in numbered lists that renumber and at section breaks', async () => {
		for (const name of [
			'issue-355-numbered-section-break-nextpage',
			'issue-355-numbered-section-break-paragraph',
			'issue-356-empty-numbered-paragraphs',
			'issue-421-number-from-first-run',
			'issue-590-list-counter-shared-by-abstractnum',
		])
			exerciseStructure(await load(name));
	});

	it('match a full pass beside border groups and contextual spacing', async () => {
		for (const name of [
			'issue-583-border-group-with-spacing',
			'issue-388-compound-top-borders',
			'issue-359-contextual-spacing-both-control',
			'issue-347-contextual-spacing-implicit-normal',
		])
			exerciseStructure(await load(name));
	});

	it('match a full pass in table cells with a table style', async () => {
		exerciseStructure(await load('issue-353-table-style-precedence'));
	});

	it('match a full pass beside tracked changes in every display mode', () => {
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
				{
					type: 'paragraph',
					id: 'b',
					runs: [
						{
							text: 'Reformatted',
							bold: true,
							formatRevision: { id: 'f', kind: 'formatChange', author: 'Ada' },
						},
					],
				},
				{ type: 'paragraph', id: 'c', runs: [{ text: 'Plain paragraph' }] },
			],
		};
		for (const mode of ['all', 'final', 'original', 'simple'] as const)
			exerciseStructure(model, () => mode);
	});
});
