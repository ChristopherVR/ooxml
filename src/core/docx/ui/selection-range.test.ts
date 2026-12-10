import { describe, expect, it } from 'vitest';
import { Schema, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { Block, DocumentModel, Paragraph, TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { markSpecs } from './schema-marks';
import { runToInlineNodes } from './run-adapter';
import { selectionRange } from './selection-range';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+' },
		paragraph: { group: 'block', content: 'inline*', attrs: { id: { default: '' } } },
		table: { group: 'block', content: 'tableRow+' },
		tableRow: { content: 'tableCell+' },
		tableCell: { content: 'paragraph+' },
		text: { group: 'inline' },
		hardBreak: { group: 'inline', inline: true },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});

const paragraph = (id: string, runs: TextRun[]): Paragraph => ({ type: 'paragraph', id, runs });
const blocks: Block[] = [
	paragraph('intro', [{ text: 'Intro' }]),
	// Two runs of the same formatting: the editor holds them as one text node.
	paragraph('styled', [
		{ text: 'Hello ' },
		{ text: 'bold', bold: true },
		{ text: ' wor' },
		{ text: 'ld' },
	]),
	{
		type: 'table',
		id: 'grid',
		rows: [
			[
				{ paragraphs: [paragraph('left', [{ text: 'Left' }])] },
				{
					paragraphs: [
						paragraph('top', [{ text: 'Top' }]),
						paragraph('right', [{ text: 'Right' }]),
					],
				},
			],
		],
	},
	paragraph('field', [
		{ text: 'Name: ' },
		{ text: '', fieldChar: 'begin' },
		{ text: '', fieldCode: ' MERGEFIELD FirstName ' },
		{ text: '', fieldChar: 'separate' },
		{ text: 'Ann', field: { instr: 'MERGEFIELD FirstName' } },
		{ text: '', fieldChar: 'end' },
		{ text: ' here.' },
	]),
	paragraph('empty', []),
];
const model = { blocks } as DocumentModel;

const node = (block: Paragraph): ProseMirrorNode =>
	schema.node(
		'paragraph',
		{ id: block.id },
		block.runs.flatMap((run) => runToInlineNodes(run, schema)),
	);
const doc = schema.node(
	'doc',
	null,
	blocks.map((block) =>
		block.type === 'paragraph'
			? node(block)
			: schema.node(
					'table',
					null,
					block.rows.map((row) =>
						schema.node(
							'tableRow',
							null,
							row.map((cell) => schema.node('tableCell', null, cell.paragraphs.map(node))),
						),
					),
				),
	),
);

/** The editor position before character `index` of the first text node holding `text`. */
function at(text: string, index = 0): number {
	let found = -1;
	doc.descendants((child, pos) => {
		if (found < 0 && child.isText && child.text!.includes(text))
			found = pos + child.text!.indexOf(text) + index;
		return found < 0;
	});
	if (found < 0) throw new Error(`No ${text}`);
	return found;
}

const range = (from: number, to = from) => selectionRange(doc, from, to, model);

describe('selectionRange', () => {
	it('places a selection inside one run', () => {
		expect(range(at('Intro', 1), at('Intro', 4))).toEqual({
			start: { paragraphId: 'p0', runIndex: 0, offset: 1 },
			end: { paragraphId: 'p0', runIndex: 0, offset: 4 },
			text: 'ntr',
		});
	});

	it('counts the runs of the model, also where the editor holds two of them as one', () => {
		expect(range(at('Hello', 2), at('wor', 4))).toEqual({
			start: { paragraphId: 'p1', runIndex: 0, offset: 2 },
			end: { paragraphId: 'p1', runIndex: 3, offset: 1 },
			text: 'llo bold worl',
		});
	});

	it('ends in the run it closes and starts in the run it opens', () => {
		expect(range(at('bold'), at('bold', 4))).toEqual({
			start: { paragraphId: 'p1', runIndex: 1, offset: 0 },
			end: { paragraphId: 'p1', runIndex: 1, offset: 4 },
			text: 'bold',
		});
	});

	it('spans paragraphs and table cells, with the ids loading the saved file gives them', () => {
		expect(range(at('Intro', 2), at('Right', 2))).toEqual({
			start: { paragraphId: 'p0', runIndex: 0, offset: 2 },
			end: { paragraphId: 't2-r0c1p1', runIndex: 0, offset: 2 },
			text: 'tro\nHello bold world\nLeft\nTop\nRi',
		});
		expect(range(at('Top', 1))?.start).toEqual({
			paragraphId: 't2-r0c1p0',
			runIndex: 0,
			offset: 1,
		});
	});

	it('counts the markers of a field as runs and its result as one', () => {
		expect(range(at('Ann'), at('Ann', 3))).toEqual({
			start: { paragraphId: 'p3', runIndex: 4, offset: 0 },
			end: { paragraphId: 'p3', runIndex: 4, offset: 3 },
			text: 'Ann',
		});
		// Around the whole field, markers included: the text is the result's, as findDocxText finds it.
		expect(range(at('Name: ', 6), at(' here.'))).toMatchObject({
			start: { runIndex: 4, offset: 0 },
			end: { runIndex: 4, offset: 3 },
			text: 'Ann',
		});
		// A caret before the field stays in the text run before it.
		expect(range(at('Name: ', 6))?.start).toEqual({ paragraphId: 'p3', runIndex: 0, offset: 6 });
	});

	it('gives a caret one position, also at the end of a paragraph and in an empty one', () => {
		expect(range(at('Hello', 3))).toEqual({
			start: { paragraphId: 'p1', runIndex: 0, offset: 3 },
			end: { paragraphId: 'p1', runIndex: 0, offset: 3 },
			text: '',
		});
		expect(range(at('Intro', 5))?.start).toEqual({ paragraphId: 'p0', runIndex: 0, offset: 5 });
		const empty = doc.content.size - 1;
		expect(range(empty)?.start).toEqual({ paragraphId: 'p4', runIndex: 0, offset: 0 });
	});

	it('gives nothing for an end outside a paragraph or a paragraph the model does not hold', () => {
		expect(range(0, at('Intro'))).toBeUndefined();
		expect(
			selectionRange(doc, at('Intro', 1), at('Intro', 2), { blocks: [] } as never),
		).toBeUndefined();
	});
});
