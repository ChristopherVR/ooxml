import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { markSpecs } from './schema-marks';
import { runToInlineNodes } from './run-adapter';
import { decorationRanges, fieldShadingRanges, type DocxDecoration } from './field-shading-ranges';
import type { DocxRevealTarget } from './reveal-range';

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
const paragraph = (id: string, runs: TextRun[]) =>
	schema.node(
		'paragraph',
		{ id },
		runs.flatMap((run) => runToInlineNodes(run, schema)),
	);
const complex = (instr: string, result: TextRun[]): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	...result,
	{ text: '', fieldChar: 'end' },
];
// Positions: `Hi ` 1-4, the simple field `Ann` 4-7; in p1 the QUOTE field 9-19 (begin 9, `a` 12,
// the nested PAGE field 13-18), ` x` 19-21; in p2 the control tagged City 23-27.
const doc = schema.node('doc', null, [
	paragraph('p0', [
		{ text: 'Hi ' },
		{
			text: 'Ann',
			field: { instr: 'MERGEFIELD FirstName', simple: true },
			fieldInstanceId: 'p0:f0',
		},
	]),
	paragraph('p1', [
		...complex('QUOTE', [
			{ text: 'a', field: { instr: 'QUOTE' } },
			...complex('PAGE', [{ text: '1', field: { instr: 'PAGE' } }]),
		]),
		{ text: ' x' },
	]),
	paragraph('p2', [
		{ text: 'City', contentControl: { id: '7', level: 'inline', kind: 'richText', tag: 'City' } },
	]),
]);
const caret = (at: number) => ({ from: at, to: at });

describe('fieldShadingRanges', () => {
	it('shades every field from begin to end, a nested field with its outer one', () => {
		expect(fieldShadingRanges(doc, 'always', caret(2))).toEqual([
			{ from: 4, to: 7 },
			{ from: 9, to: 19 },
		]);
		expect(fieldShadingRanges(doc, 'never', caret(5))).toEqual([]);
	});

	it('shades only the fields the selection touches when set to selected', () => {
		expect(fieldShadingRanges(doc, 'selected', caret(5))).toEqual([{ from: 4, to: 7 }]);
		expect(fieldShadingRanges(doc, 'selected', caret(16))).toEqual([{ from: 9, to: 19 }]);
		// A caret beside a field is not in it.
		expect(fieldShadingRanges(doc, 'selected', caret(4))).toEqual([]);
		expect(fieldShadingRanges(doc, 'selected', { from: 2, to: 13 })).toEqual([
			{ from: 4, to: 7 },
			{ from: 9, to: 19 },
		]);
	});
});

describe('decorationRanges', () => {
	it('gives each target that resolves its range and class, in order, and skips the others', () => {
		const decorations: DocxDecoration[] = [
			{ target: { fieldInstanceId: 'p0:f0' }, className: 'to-check' },
			{ target: { contentControlTag: 'City' }, className: ' place ' },
			{ target: { paragraphId: 'p1' }, className: 'row', box: 'block' },
			{ target: { paragraphId: 'p2' }, className: 'line', box: 'inline' },
			{ target: { contentControlTag: 'Country' }, className: 'gone' },
			{ target: { contentControlId: '7' }, className: '' },
			{ target: {} as DocxRevealTarget, className: 'malformed' },
			{ target: 'City' as unknown as DocxRevealTarget, className: 'not-an-object' },
			null as unknown as DocxDecoration,
		];
		expect(decorationRanges(doc, decorations)).toEqual([
			{ from: 4, to: 7, className: 'to-check' },
			{ from: 23, to: 27, className: 'place' },
			{ from: 9, to: 21, className: 'row', box: 'block' },
			{ from: 23, to: 27, className: 'line' },
		]);
	});
});
