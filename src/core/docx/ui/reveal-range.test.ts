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
