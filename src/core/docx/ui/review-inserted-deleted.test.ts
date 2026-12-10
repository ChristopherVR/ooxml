import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { TextRun } from '../model';
import { markSpecs } from './schema-marks';
import { appendInlineNode, runToInlineNodes } from './run-adapter';
import { collectRevisionRanges, rejectAllChanges, rejectRevisionRange } from './review-commands';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', toDOM: () => ['p', 0] },
		text: { group: 'inline' },
		equation: {
			group: 'inline',
			inline: true,
			atom: true,
			attrs: { omml: { default: '' }, display: { default: false }, format: { default: null } },
		},
	},
	marks: markSpecs,
});
const date = '2026-01-01T00:00:00Z';
const ann = { kind: 'insert', id: '1', author: 'Ann', date } as const;
const ben = { kind: 'delete', id: '2', author: 'Ben', date } as const;

function view(runs: TextRun[]) {
	const doc = schema.node('doc', null, [
		schema.node(
			'paragraph',
			null,
			runs.flatMap((run) => runToInlineNodes(run, schema)),
		),
	]);
	const host = {
		state: EditorState.create({ schema, doc }),
		editable: true,
		dispatch(tr: Transaction) {
			this.state = this.state.apply(tr);
		},
		focus() {},
	};
	return host as unknown as EditorView;
}

const runsOf = (editor: EditorView): TextRun[] => {
	const runs: TextRun[] = [];
	editor.state.doc.firstChild!.forEach((child) => appendInlineNode(runs, child));
	return runs;
};

describe('a run inserted and then deleted in the editor', () => {
	const source: TextRun[] = [
		{ text: 'Keep ' },
		{ text: 'gone', revision: ben, insertion: ann, bold: true },
	];

	it('is the insertion again once its deletion is rejected, as Word leaves it', () => {
		const editor = view(source);
		const deletion = collectRevisionRanges(editor.state.doc).find(
			(range) => range.kind === 'delete',
		)!;
		rejectRevisionRange(editor, deletion);
		const gone = runsOf(editor).find((run) => run.text === 'gone')!;
		expect(gone.revision).toMatchObject({ kind: 'insert', id: '1', author: 'Ann' });
		expect(gone.insertion).toBeUndefined();
		expect(gone.bold).toBe(true);
		expect(collectRevisionRanges(editor.state.doc).map((range) => range.kind)).toEqual(['insert']);
	});

	it('is gone after Reject All, which takes the insertion too', () => {
		const editor = view(source);
		rejectAllChanges(editor);
		expect(
			runsOf(editor)
				.map((run) => run.text)
				.join(''),
		).toBe('Keep ');
	});
});

describe('an equation inserted and then deleted in the editor', () => {
	const equation = { omml: '<m:oMath/>', display: false };
	const source: TextRun[] = [
		{ text: 'Keep ' },
		{ text: '', equation, revision: ben, insertion: ann },
	];

	it('is the insertion again once its deletion is rejected', () => {
		const editor = view(source);
		const deletion = collectRevisionRanges(editor.state.doc).find(
			(range) => range.kind === 'delete',
		)!;
		rejectRevisionRange(editor, deletion);
		const atom = runsOf(editor).find((run) => run.equation)!;
		expect(atom.revision).toMatchObject({ kind: 'insert', id: '1', author: 'Ann' });
		expect(atom.insertion).toBeUndefined();
		expect(collectRevisionRanges(editor.state.doc).map((range) => range.kind)).toEqual(['insert']);
	});

	it('is gone after Reject All, like inserted and deleted text', () => {
		const editor = view(source);
		rejectAllChanges(editor);
		expect(runsOf(editor).some((run) => run.equation)).toBe(false);
		expect(
			runsOf(editor)
				.map((run) => run.text)
				.join(''),
		).toBe('Keep ');
	});

	it('stays when Reject All names only the deleting reviewer', () => {
		const editor = view(source);
		rejectAllChanges(editor, { authors: ['Ben'] });
		expect(runsOf(editor).find((run) => run.equation)?.revision).toMatchObject({
			kind: 'insert',
			author: 'Ann',
		});
	});
});
