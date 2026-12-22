// @vitest-environment jsdom
// The body of a shared document with values in it that no editor writes.
import { createDocument, validateDocumentModel, type Block, type Table } from 'ooxml-core/docx';
import { leftOut } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkSharedBodies, docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';
import * as sharedBody from './shared-body';

beforeAll(() => checkSharedBodies(sharedBody));

const model = () => ({
	...createDocument(),
	blocks: [
		{ type: 'paragraph', id: 'p1', runs: [{ text: 'one', bold: true }] },
		{
			type: 'table',
			id: 't1',
			rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c1', runs: [{ text: 'cell' }] }] }]],
		},
		{ type: 'paragraph', id: 'p2', runs: [{ text: 'two' }] },
	] satisfies Block[],
});
const shared = (doc: ProseMirrorNode, prior = model(), before?: ProseMirrorNode) =>
	docToModel(doc, prior, before, true);
/** `doc` with other attributes on its nodes of one type. */
function having(doc: ProseMirrorNode, type: string, attrs: Record<string, unknown>) {
	const change = (node: ProseMirrorNode): ProseMirrorNode =>
		node.isText
			? node
			: node.type.create(
					node.type.name === type ? { ...node.attrs, ...attrs } : node.attrs,
					node.children.map(change),
					node.marks,
				);
	return change(doc);
}
const textOf = (block: Block): string =>
	block.type === 'paragraph'
		? block.runs.map((run) => run.text).join('')
		: block.rows
				.flat()
				.flatMap((cell) => cell.paragraphs.map(textOf))
				.join('|');

describe('a shared body', () => {
	it('is the same model as an unshared one, block by block, when nothing is wrong', () => {
		const doc = modelToDoc(model());
		expect(sharedBody.soundNode(doc)).toBe(doc);
		const plain = docToModel(doc, model());
		const count = leftOut.count;
		const read = shared(doc);
		expect(read.blocks).toEqual(plain.blocks);
		expect(JSON.stringify(read.blocks)).toBe(JSON.stringify(plain.blocks));
		expect(leftOut.count).toBe(count);
	});

	it.each<[string, string, Record<string, unknown>]>([
		['text for a list of tab stops', 'paragraph', { tabStops: 'x' }],
		['an object for the bookmarks', 'paragraph', { bookmarks: { length: 2 } }],
		['anchors that are nothing', 'paragraph', { bookmarkAnchors: [null] }],
		['an alignment that does not exist', 'paragraph', { align: 'sideways' }],
		['a style that is no text', 'paragraph', { style: { toString: 1, valueOf: 1 } }],
		['a spacing that is no number', 'paragraph', { spacingBeforeTwips: 'wide' }],
		['a change without its author', 'paragraph', { markRevision: { kind: 'insert' } }],
		['source markup that does not parse', 'paragraph', { sourceParagraphPropertiesXml: '<w:pPr' }],
		['margins that are no JSON', 'table', { cellMargins: '{' }],
		['a grid of words', 'table', { grid: '["a"]' }],
		['a change from nowhere', 'table', { propertyRevision: { prior: { cells: 3 } } }],
		['borders that are no JSON', 'tableCell', { directBorders: '{', margins: 'null' }],
		['a cell over more rows than there are', 'tableCell', { rowspan: 1e9 }],
		['row properties that are a list', 'tableRow', { properties: [1] }],
		['a page colour that is no colour', 'doc', { pageColor: 'red;' }],
		['a number format that does not exist', 'doc', { footnoteNumFmt: 'runes' }],
	])('can be saved with %s, and keeps its text', (_name, type, attrs) => {
		const read = shared(having(modelToDoc(model()), type, attrs));
		expect(read.blocks.map(textOf)).toEqual(['one', 'cell', 'two']);
		expect(validateDocumentModel(read)).toEqual([]);
	});

	it('leaves out only the wrong value of a paragraph or a run', () => {
		const doc = having(modelToDoc(model()), 'paragraph', { align: 'center', tabStops: 'x' });
		expect(shared(doc).blocks[0]).toMatchObject({ align: 'center', runs: [{ bold: true }] });
		expect(shared(doc).blocks[0]).not.toHaveProperty('tabStops');
	});

	it('reads marks and inline objects whose JSON is broken', () => {
		const text = schema.text('one', [
			schema.mark('contentControl', { data: '{', outer: '3' }),
			schema.mark('insertion', { id: '1', author: 'Ada', move: 'x' }),
		]);
		const picture = schema.node('image', { format: '{', effects: '[', widthPx: 'wide' });
		const paragraph = schema.node('paragraph', { id: 'p1' }, [
			text,
			picture,
			schema.node('ruby', { guide: 'x', format: 'null' }),
		]);
		const read = shared(schema.node('doc', null, [paragraph]));
		expect(textOf(read.blocks[0]!)).toBe('one');
		expect(read.blocks[0]).toMatchObject({ runs: [{ revision: { kind: 'insert' } }] });
		expect(validateDocumentModel(read)).toEqual([]);
	});

	it('keeps what did not change as it is, so that only an edited paragraph is read again', () => {
		const doc = having(modelToDoc(model()), 'paragraph', { tabStops: 'x' });
		const read = shared(doc);
		const edited = doc.copy(
			doc.content.replaceChild(2, schema.node('paragraph', { id: 'p2' }, schema.text('new'))),
		);
		const next = docToModel(edited, read, doc, true);
		expect(next.blocks[0]).toBe(read.blocks[0]);
		expect(next.blocks[1]).toBe(read.blocks[1]);
		expect(textOf(next.blocks[2]!)).toBe('new');
	});

	it('keeps the table from before a recorded change', () => {
		const doc = modelToDoc(model());
		const table = doc.child(1);
		const prior = {
			table: { ...table.attrs, alignment: 'center', cellMargins: '{' },
			rows: [{ properties: null }],
			cells: [[{ margins: '{' }]],
		};
		const changed = having(doc, 'table', {
			propertyRevision: { id: 'r', author: 'Ada', date: '2026-01-01T00:00:00Z', prior },
		});
		const read = shared(changed).blocks[1] as Table;
		expect(read.formatRevision).toMatchObject({ kind: 'tableChange', author: 'Ada' });
	});
});
