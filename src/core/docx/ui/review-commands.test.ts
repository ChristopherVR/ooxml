import { describe, expect, it, vi } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { history, undo, redo } from 'prosemirror-history';
import { trackChangesPlugin } from './track-changes-mode';
import { reviewMarks } from './review-schema';
import {
	acceptAllChanges,
	acceptRevisionRange,
	changeAtCursor,
	collectRevisionRanges,
	hasAnyChange,
	hasChangeAtCursor,
	rejectRevisionRange,
} from './review-commands';

const schema = new Schema({
	nodes: { doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {} },
	marks: { insertion: reviewMarks.insertion, deletion: reviewMarks.deletion },
});
function view(editable = true, recording = false): EditorView {
	const doc = schema.node(
		'doc',
		null,
		schema.node('paragraph', null, [
			schema.text('Ada', [schema.marks.insertion!.create({ id: 'legacy', author: 'Ada' })]),
			schema.text('Grace', [schema.marks.insertion!.create({ id: 'legacy', author: 'Grace' })]),
		]),
	);
	const host = {
		state: EditorState.create({
			doc,
			plugins: recording
				? [
						history(),
						trackChangesPlugin(
							() => 'Ada',
							() => true,
						),
					]
				: [],
		}),
		editable,
		dispatch(tr: Transaction) {
			this.state = this.state.apply(tr);
		},
		focus() {},
	};
	return host as unknown as EditorView;
}
describe('shared revision resolution', () => {
	it('reuses review queries while the caret moves and invalidates them on accept and undo', () => {
		const editor = view(true, true);
		expect(hasAnyChange(editor)).toBe(true);
		expect(hasChangeAtCursor(editor)).toBe(true);
		const scan = vi.spyOn(editor.state.doc, 'descendants');
		try {
			editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 4)));
			expect(hasAnyChange(editor)).toBe(true);
			expect(hasChangeAtCursor(editor)).toBe(true);
			expect(scan).not.toHaveBeenCalled();
		} finally {
			scan.mockRestore();
		}
		acceptAllChanges(editor);
		expect(hasAnyChange(editor)).toBe(false);
		expect(hasChangeAtCursor(editor)).toBe(false);
		expect(undo(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
		expect(hasAnyChange(editor)).toBe(true);
		expect(hasChangeAtCursor(editor)).toBe(true);
	});

	it('undoes and redoes resolution without changing the original author', () => {
		const editor = view(true, true);
		const before = editor.state.doc;
		rejectRevisionRange(editor, collectRevisionRanges(before)[1]!);
		expect(editor.state.doc.textContent).toBe('Ada');
		expect(undo(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
		expect(editor.state.doc.eq(before)).toBe(true);
		expect(redo(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
		expect(editor.state.doc.textContent).toBe('Ada');
	});
	it('keeps legacy colliding IDs from different authors separate', () => {
		const editor = view();
		expect(collectRevisionRanges(editor.state.doc).map((range) => range.author)).toEqual([
			'Ada',
			'Grace',
		]);
		rejectRevisionRange(editor, collectRevisionRanges(editor.state.doc)[0]!);
		expect(editor.state.doc.textContent).toBe('Grace');
		expect(collectRevisionRanges(editor.state.doc)[0]!.author).toBe('Grace');
	});
	it('names the change at the caret, else the next one, with its author', () => {
		const editor = view();
		expect(changeAtCursor(undefined)).toBeUndefined();
		editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 5)));
		expect(changeAtCursor(editor)).toMatchObject({ author: 'Grace', from: 4, to: 9 });
		editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1)));
		expect(changeAtCursor(editor)?.author).toBe('Ada');
	});
	it('accepts one author without accepting a colliding peer revision', () => {
		const editor = view();
		acceptRevisionRange(editor, collectRevisionRanges(editor.state.doc)[0]!);
		expect(editor.state.doc.textContent).toBe('AdaGrace');
		expect(collectRevisionRanges(editor.state.doc).map((range) => range.author)).toEqual(['Grace']);
	});
	it('blocks direct revision mutations in a read-only view', () => {
		const editor = view(false);
		const before = editor.state.doc;
		const range = collectRevisionRanges(before)[0]!;
		acceptRevisionRange(editor, range);
		rejectRevisionRange(editor, range);
		expect(acceptAllChanges(editor)).toBe(false);
		expect(editor.state.doc).toBe(before);
	});
	it('ignores a stale revision range after it has already been resolved', () => {
		const editor = view();
		const range = collectRevisionRanges(editor.state.doc)[0]!;
		rejectRevisionRange(editor, range);
		rejectRevisionRange(editor, range);
		expect(editor.state.doc.textContent).toBe('Grace');
		expect(collectRevisionRanges(editor.state.doc)[0]!.author).toBe('Grace');
	});

	it('collects ranges again only in the blocks an edit replaced', () => {
		const insert = (id: string) => schema.marks.insertion!.create({ id, author: 'Ada' });
		const remove = (id: string) => schema.marks.deletion!.create({ id, author: 'Grace' });
		const doc = schema.node('doc', null, [
			schema.node('paragraph', null, [schema.text('Kept '), schema.text('added', [insert('1')])]),
			schema.node('paragraph', null, [schema.text('Plain text')]),
			schema.node('paragraph', null, [
				schema.text('gone', [remove('2')]),
				schema.text('more', [remove('2')]),
				schema.text(' tail'),
			]),
		]);
		const fresh = (node: typeof doc) => schema.nodeFromJSON(node.toJSON());
		expect(collectRevisionRanges(doc)).toEqual(collectRevisionRanges(fresh(doc)));
		let state = EditorState.create({ doc });
		state = state.apply(state.tr.insertText('typed ', 1));
		const untouched = vi.spyOn(state.doc.child(2), 'descendants');
		try {
			const ranges = collectRevisionRanges(state.doc);
			expect(untouched).not.toHaveBeenCalled();
			expect(ranges).toEqual(collectRevisionRanges(fresh(state.doc)));
			expect(ranges.map(({ kind, from, to }) => [kind, from, to])).toEqual([
				['insert', 12, 17],
				['delete', 31, 39],
			]);
		} finally {
			untouched.mockRestore();
		}
		state = state.apply(state.tr.split(3));
		expect(collectRevisionRanges(state.doc)).toEqual(collectRevisionRanges(fresh(state.doc)));
	});
});
