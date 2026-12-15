import { expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { markSpecs } from './schema-marks';
import { runToInlineNodes } from './run-adapter';
import { revealRange } from './reveal-range';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: {
			content: 'inline*',
			attrs: { id: { default: '' }, contentControl: { default: null } },
		},
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});
const paragraph = (runs: TextRun[], contentControl: unknown = null) =>
	schema.node(
		'paragraph',
		{ contentControl },
		runs.flatMap((run) => runToInlineNodes(run, schema)),
	);
const field = { field: { instr: 'MERGEFIELD FirstName', simple: true }, fieldInstanceId: 'p2:f0' };
// Positions: Intro 1-6, Hi 8, the field 11-18, the inline control 21-25, the block control 26-34.
const doc = schema.node('doc', null, [
	paragraph([{ text: 'Intro' }]),
	paragraph([
		{ text: 'Hi ' },
		{ text: 'Ann', ...field },
		{ text: ' Lee', bold: true, ...field },
		{ text: ' ' },
	]),
	paragraph([
		{ text: 'City', contentControl: { id: '7', level: 'inline', kind: 'richText', tag: 'City' } },
	]),
	paragraph([{ text: 'Status' }], { id: '9', level: 'block', kind: 'richText', tag: 'Status' }),
]);

it('covers every result run of a simple field', () => {
	expect(revealRange(doc, { fieldInstanceId: 'p2:f0' })).toEqual({ from: 11, to: 18 });
});

it('finds a content control by id or by tag, inline or around paragraphs', () => {
	expect(revealRange(doc, { contentControlId: '7' })).toEqual({ from: 21, to: 25 });
	expect(revealRange(doc, { contentControlTag: 'City' })).toEqual({ from: 21, to: 25 });
	expect(revealRange(doc, { contentControlTag: 'Status' })).toEqual({ from: 26, to: 34 });
});

it('finds nothing for a name the document does not hold', () => {
	expect(revealRange(doc, { fieldInstanceId: 'p9:f0' })).toBeUndefined();
	expect(revealRange(doc, { contentControlTag: 'Country' })).toBeUndefined();
});

// Content offsets: "On " 0-3, "[da" 3-6, "te]" 6-9, a field's begin marker 9-10, " at [x]" 10-17;
// each position is the offset plus one.
const spans = schema.node('doc', null, [
	schema.node(
		'paragraph',
		{ id: 'p1' },
		[
			{ text: 'On ' },
			{ text: '[da', bold: true },
			{ text: 'te]' },
			{ text: '', fieldChar: 'begin' as const },
			{ text: ' at [x]' },
		].flatMap((run) => runToInlineNodes(run, schema)),
	),
]);
const text = (range: { from: number; to: number } | undefined) =>
	range && spans.textBetween(range.from, range.to);

it('narrows a paragraph to a span of its content, across runs', () => {
	expect(revealRange(spans, { paragraphId: 'p1', start: 3, end: 9 })).toEqual({ from: 4, to: 10 });
	expect(text(revealRange(spans, { paragraphId: 'p1', start: 3, end: 9 }))).toBe('[date]');
});

it('counts a field marker as one, as Print Layout does in data-source offsets', () => {
	// Ends before the marker, starts after it, takes it in.
	expect(revealRange(spans, { paragraphId: 'p1', start: 6, end: 9 })).toEqual({ from: 7, to: 10 });
	expect(revealRange(spans, { paragraphId: 'p1', start: 14, end: 17 })).toEqual({
		from: 15,
		to: 18,
	});
	expect(text(revealRange(spans, { paragraphId: 'p1', start: 14, end: 17 }))).toBe('[x]');
	expect(revealRange(spans, { paragraphId: 'p1', start: 6, end: 13 })).toEqual({
		from: 7,
		to: 14,
	});
	expect(text(revealRange(spans, { paragraphId: 'p1', start: 6, end: 13 }))).toBe('te] at');
});

it('runs a paragraph span from its start, or to its end, when one of them is missing', () => {
	expect(text(revealRange(spans, { paragraphId: 'p1', start: 14 }))).toBe('[x]');
	expect(text(revealRange(spans, { paragraphId: 'p1', end: 2 }))).toBe('On');
	expect(revealRange(spans, { paragraphId: 'p1' })).toEqual({ from: 1, to: 18 });
});

it('finds nothing for an empty span, one past the content, or a negative or fractional offset', () => {
	expect(revealRange(spans, { paragraphId: 'p1', start: 3, end: 3 })).toBeUndefined();
	expect(revealRange(spans, { paragraphId: 'p1', start: 5, end: 4 })).toBeUndefined();
	expect(revealRange(spans, { paragraphId: 'p1', start: 3, end: 18 })).toBeUndefined();
	expect(revealRange(spans, { paragraphId: 'p1', start: 17 })).toBeUndefined();
	expect(revealRange(spans, { paragraphId: 'p1', start: -1, end: 2 })).toBeUndefined();
	expect(revealRange(spans, { paragraphId: 'p1', start: 1.5, end: 2 })).toBeUndefined();
});
