import { expect, it } from 'vitest';
import { Fragment, Schema, Slice } from 'prosemirror-model';
import { EditorState, type Transaction } from 'prosemirror-state';
import { markSpecs } from './schema-marks';
import { paragraphAttrs } from './paragraph-attributes';
import { trackChangesPlugin } from './track-changes-mode';
import { paragraphMarksWithin } from './track-paragraph-marks';

const attrs = Object.fromEntries(
	Object.entries(paragraphAttrs({ type: 'paragraph', id: '', runs: [] })).map(([key, value]) => [
		key,
		{ default: value },
	]),
);
const schema = new Schema({
	nodes: {
		doc: { content: 'block+', attrs: { sections: { default: null } } },
		paragraph: { content: 'inline*', group: 'block', attrs },
		cell: { content: 'paragraph+', group: 'block' },
		text: { group: 'inline' },
	},
	marks: markSpecs,
});
const p = (id: string, text: string) => schema.node('paragraph', { id }, schema.text(text));
function apply(doc: ReturnType<typeof schema.node>, edit: (state: EditorState) => Transaction) {
	let state = EditorState.create({
		doc,
		plugins: [
			trackChangesPlugin(
				() => 'Ada',
				() => true,
			),
		],
	});
	state = state.apply(edit(state));
	return state.doc;
}

it('finds only marks that a following paragraph can merge with', () => {
	const doc = schema.node('doc', null, [
		schema.node('cell', null, [p('a', 'One'), p('b', 'Two')]),
		p('c', 'Three'),
		p('d', 'Four'),
	]);
	expect(paragraphMarksWithin(doc, 0, doc.content.size)).toEqual([1, 12]);
});

it('marks no deletion on a mark that ends a section', () => {
	const doc = schema.node('doc', { sections: '[{"endsAtBlockId":"a"}]' }, [
		p('a', 'One'),
		p('b', 'Two'),
	]);
	const result = apply(doc, (state) => state.tr.delete(2, 8));
	expect(result.firstChild!.attrs.markRevision).toBeNull();
	expect(result.childCount).toBe(2);
});

it('keeps a foreign inserted mark as the insertion under the deletion', () => {
	const foreign = { kind: 'insert', author: 'Bob', id: 'r1', date: 'd' };
	const doc = schema.node('doc', null, [
		schema.node('paragraph', { id: 'a', markRevision: foreign }, schema.text('One')),
		p('b', 'Two'),
	]);
	const result = apply(doc, (state) => state.tr.delete(2, 8));
	expect(result.firstChild!.attrs.markRevision).toMatchObject({ kind: 'delete', author: 'Ada' });
	expect(result.firstChild!.attrs.markInsertion).toEqual(foreign);
});

it('marks the paragraphs of a pasted slice inserted at a paragraph boundary', () => {
	const doc = schema.node('doc', null, [p('a', 'One'), p('b', 'Two')]);
	const slice = new Slice(Fragment.from([p('x', 'New'), p('y', 'Next')]), 0, 0);
	const result = apply(doc, (state) => state.tr.replace(5, 5, slice));
	expect(result.childCount).toBe(4);
	expect([0, 1, 2, 3].map((index) => result.child(index).attrs.markRevision?.kind)).toEqual([
		undefined,
		'insert',
		'insert',
		undefined,
	]);
	expect(result.child(3).attrs.id).toBe('b');
});

it('leaves the pending mark of a split paragraph on its last part only', () => {
	const pending = { kind: 'insert', author: 'Bob', id: 'r1', date: 'd' };
	const doc = schema.node('doc', null, [
		schema.node('paragraph', { id: 'a', markRevision: pending }, schema.text('One')),
		p('b', 'Two'),
	]);
	const slice = new Slice(Fragment.from([p('x', 'New'), p('y', 'Next')]), 1, 1);
	const result = apply(doc, (state) => state.tr.replace(2, 2, slice));
	expect(result.childCount).toBe(3);
	expect(result.child(0).attrs.markRevision).toMatchObject({ kind: 'insert', author: 'Ada' });
	expect(result.child(1).attrs).toMatchObject({ id: 'a', markRevision: pending });
	expect(result.child(0).attrs.id).not.toBe('a');
});

it('moves the last mark of a cell to whole paragraphs inserted after it', () => {
	const doc = schema.node('doc', null, [schema.node('cell', null, [p('a', 'One')]), p('b', 'Two')]);
	const end = 1 + doc.firstChild!.content.size;
	const slice = new Slice(Fragment.from([p('', 'New'), p('', 'Last')]), 0, 0);
	const result = apply(doc, (state) => state.tr.replace(end, end, slice));
	const cell = result.firstChild!;
	expect(cell.childCount).toBe(3);
	expect(cell.child(0).attrs.id).not.toBe('a');
	expect(cell.child(0).attrs.markRevision).toMatchObject({ kind: 'insert', author: 'Ada' });
	expect(cell.child(1).attrs.markRevision).toMatchObject({ kind: 'insert', author: 'Ada' });
	expect(cell.child(2).attrs).toMatchObject({ id: 'a', markRevision: null });
});
