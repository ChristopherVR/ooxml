import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { decorationRanges } from './field-shading-ranges';
import { markSpecs } from './schema-marks';
import { runToInlineNodes } from './run-adapter';
import { revealRange } from './reveal-range';

// The editor keeps a block control around a table as a node attribute on the paragraphs before
// it, on the table and on the paragraphs after it.
const schema = new Schema({
	nodes: {
		doc: { content: '(paragraph | table)+' },
		paragraph: {
			content: 'inline*',
			attrs: { id: { default: '' }, contentControl: { default: null } },
		},
		table: { content: 'tableRow+', attrs: { contentControl: { default: null } } },
		tableRow: { content: 'tableCell+', attrs: { properties: { default: null } } },
		tableCell: { content: 'paragraph+', attrs: { contentControl: { default: null } } },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});
const status = { id: '5', level: 'block', kind: 'richText', tag: 'Status' };
const other = { id: '6', level: 'block', kind: 'richText', tag: 'Other' };
const paragraph = (runs: TextRun[], contentControl: unknown = null) =>
	schema.node(
		'paragraph',
		{ contentControl },
		runs.flatMap((run) => runToInlineNodes(run, schema)),
	);
const cell = (text: string) => schema.node('tableCell', null, [paragraph([{ text }])]);
const table = (contentControl: unknown) =>
	schema.node('table', { contentControl }, [
		schema.node('tableRow', null, [cell('A1'), cell('B1')]),
		schema.node('tableRow', null, [cell('A2'), cell('B2')]),
	]);
const fieldStart: TextRun[] = [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ' QUOTE ' },
	{ text: '', fieldChar: 'separate' },
];

describe('a block control around a table', () => {
	// Before 0-8, then the control: Start 8-15, the table 15-45, End 45-50; After 50-57.
	const doc = schema.node('doc', null, [
		paragraph([{ text: 'Before' }]),
		paragraph([{ text: 'Start' }], status),
		table(status),
		paragraph([{ text: 'End' }], status),
		paragraph([{ text: 'After' }]),
	]);

	it('is one range, from its first paragraph to its last, the table included', () => {
		expect(revealRange(doc, { contentControlId: '5' })).toEqual({ from: 8, to: 50 });
		expect(revealRange(doc, { contentControlTag: 'Status' })).toEqual({ from: 8, to: 50 });
	});

	it('is one decoration range, by id or by tag', () => {
		expect(
			decorationRanges(doc, [
				{ target: { contentControlId: '5' }, className: 'line' },
				{ target: { contentControlTag: 'Status' }, className: 'rule' },
			]),
		).toEqual([
			{ from: 8, to: 50, className: 'line' },
			{ from: 8, to: 50, className: 'rule' },
		]);
	});

	it('takes in the table when the first paragraph holds only the start of a field', () => {
		const fieldDoc = schema.node('doc', null, [
			paragraph(fieldStart, status),
			table(status),
			paragraph([{ text: '', fieldChar: 'end' }, { text: 'End' }], status),
		]);
		const range = revealRange(fieldDoc, { contentControlId: '5' });
		expect(range?.from).toBe(0);
		expect(range?.to).toBe(fieldDoc.content.size);
	});

	it('does not run on into a next control that has the same id', () => {
		// Word can save two controls with one id; one only reaches the other through its own table.
		const twice = schema.node('doc', null, [
			paragraph([{ text: 'Start' }], status),
			table(status),
			paragraph([{ text: 'Between' }]),
			paragraph([{ text: 'Again' }], status),
		]);
		expect(revealRange(twice, { contentControlId: '5' })).toEqual({ from: 0, to: 37 });
	});

	it('stops at a control with another id next to it', () => {
		const next = schema.node('doc', null, [
			paragraph([{ text: 'Start' }], status),
			table(status),
			paragraph([{ text: 'Other' }], other),
		]);
		expect(revealRange(next, { contentControlId: '5' })).toEqual({ from: 0, to: 37 });
	});
});
