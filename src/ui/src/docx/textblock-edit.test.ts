import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { textblockEdit } from './textblock-edit';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+' },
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
