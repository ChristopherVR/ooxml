import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { blockRangeEdit, textblockEdit } from './textblock-edit';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+', attrs: { version: { default: 1 } } },
		paragraph: { group: 'block', content: 'text*', attrs: { align: { default: null } } },
		cell: { group: 'block', content: 'paragraph+' },
		text: {},
	},
	marks: { bold: {} },
});
const p = (text: string) => schema.node('paragraph', null, text ? [schema.text(text)] : []);
const state = EditorState.create({
	doc: schema.node('doc', null, [p('aab'), schema.node('cell', null, [p('one'), p('two')]), p('')]),
});

describe('textblockEdit', () => {
	it('finds typing inside one paragraph, with a mapping across it', () => {
		const typed = state.apply(state.tr.insertText('XY', 2)).doc;
		const edit = textblockEdit(state.doc, typed);
		expect(edit?.pos).toBe(0);
		expect(edit?.after.textContent).toBe('aXYab');
		expect(edit?.map.map(10)).toBe(12);
	});

	it('handles a repeated character, a deletion and an empty paragraph', () => {
		const repeated = textblockEdit(state.doc, state.apply(state.tr.insertText('a', 2)).doc);
		expect(repeated?.map.map(20)).toBe(21);
		const deleted = textblockEdit(state.doc, state.apply(state.tr.delete(1, 3)).doc);
		expect(deleted?.after.textContent).toBe('b');
		const end = state.doc.content.size - 1;
		expect(textblockEdit(state.doc, state.apply(state.tr.insertText('x', end)).doc)?.pos).toBe(
			end - 1,
		);
	});

	it('finds an edit in a nested paragraph and in its marks', () => {
		const nested = textblockEdit(state.doc, state.apply(state.tr.insertText('!', 10)).doc);
		expect(nested?.after.textContent).toBe('one!');
		const bold = textblockEdit(
			state.doc,
			state.apply(state.tr.addMark(1, 2, schema.marks.bold!.create())).doc,
		);
		expect(bold?.pos).toBe(0);
	});

	it('refuses splits, joins, attribute changes and edits across paragraphs', () => {
		const after = (tr: typeof state.tr) => textblockEdit(state.doc, state.apply(tr).doc);
		expect(after(state.tr.split(2))).toBeNull();
		expect(after(state.tr.delete(9, 14))).toBeNull();
		expect(after(state.tr.setNodeMarkup(0, undefined, { align: 'center' }))).toBeNull();
		expect(after(state.tr.insertText('x', 2).insertText('y', 9))).toBeNull();
		expect(textblockEdit(state.doc, state.doc)).toBeNull();
	});
});

describe('blockRangeEdit', () => {
	const range = (tr: typeof state.tr, maxBlocks?: number) => {
		const edit = blockRangeEdit(state.doc, state.apply(tr).doc, maxBlocks);
		return (
			edit && {
				from: edit.from,
				toBefore: edit.toBefore,
				toAfter: edit.toAfter,
				blocks: [edit.fromIndex, edit.toIndexBefore, edit.toIndexAfter],
			}
		);
	};

	it('finds the top-level blocks a split, insert or delete replaced', () => {
		expect(range(state.tr.split(2))).toEqual({
			from: 0,
			toBefore: 5,
			toAfter: 7,
			blocks: [0, 1, 2],
		});
		expect(range(state.tr.insert(5, p('new')))).toEqual({
			from: 5,
			toBefore: 5,
			toAfter: 10,
			blocks: [1, 1, 2],
		});
		expect(range(state.tr.delete(17, 19))).toEqual({
			from: 17,
			toBefore: 19,
			toAfter: 17,
			blocks: [2, 3, 2],
		});
	});

	it('replaces a whole container for an edit inside it, and maps what follows', () => {
		expect(range(state.tr.insertText('!', 10))).toEqual({
			from: 5,
			toBefore: 17,
			toAfter: 18,
			blocks: [1, 2, 2],
		});
		const edit = blockRangeEdit(state.doc, state.apply(state.tr.split(2)).doc);
		expect(edit?.map.map(18)).toBe(20);
		expect(edit?.map.map(0)).toBe(0);
	});

	it('handles a repeated block, and refuses no change, attribute changes and large edits', () => {
		expect(range(state.tr.insert(17, p('')))).toEqual({
			from: 19,
			toBefore: 19,
			toAfter: 21,
			blocks: [3, 3, 4],
		});
		expect(range(state.tr.split(2), 1)).toBeNull();
		expect(range(state.tr.setDocAttribute('version', 2))).toBeNull();
		expect(blockRangeEdit(state.doc, state.doc)).toBeNull();
	});
});
