import { Schema, type Node } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import type { FormField, TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { formTextResults } from './form-field-commands';
import { finishFormEdit } from './form-text-format';
import { runToInlineNodes } from './run-adapter';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: {
			content: 'inline*',
			attrs: { contentControl: { default: null }, bookmarkAnchors: { default: null } },
			toDOM: () => ['p', 0],
		},
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});

const field = (
	textInput: NonNullable<FormField['textInput']>,
	name: string,
	...result: TextRun[]
) =>
	[
		{ text: '', fieldChar: 'begin', formField: { kind: 'text', name, textInput } },
		{ text: '', fieldCode: ' FORMTEXT ' },
		{ text: '', fieldChar: 'separate' },
		...result.map((run) => ({ ...run, field: { instr: 'FORMTEXT' } })),
		{ text: '', fieldChar: 'end' },
	] as TextRun[];
const paragraph = (runs: TextRun[], bookmarkAnchors: unknown = null): Node =>
	schema.node(
		'paragraph',
		{ bookmarkAnchors },
		runs.flatMap((run) => runToInlineNodes(run, schema)),
	);
const around = (name: string, from: number, to: number) => [
	{ name, edge: 'start', offset: from },
	{ name, edge: 'end', offset: to },
];

/** The results of the text fields after every calculation ran. */
function recalculated(...paragraphs: Node[]): string[] {
	const doc = schema.node('doc', null, paragraphs);
	const state = EditorState.create({ schema, doc, selection: TextSelection.atStart(doc) });
	const after = finishFormEdit(state, undefined, true)?.doc ?? doc;
	return formTextResults(after).map(({ from, to }) => after.textBetween(from, to));
}
const total = (formula: string) =>
	paragraph(field({ type: 'calculated', default: formula }, 'Total', { text: '0' }));

describe('calculated legacy text fields', () => {
	it('read a bookmark’s own text, by name without regard to case', () => {
		const price = paragraph([{ text: 'Item 7 costs 1,250.50 net' }], around('Price', 13, 21));
		expect(recalculated(price, total('=PRICE*2'))).toEqual(['2501']);
	});

	it('prefer a field to the bookmark Word keeps around it', () => {
		const quantity = paragraph(
			field({ type: 'number' }, 'Qty', { text: '3' }),
			around('Qty', 0, 5),
		);
		expect(recalculated(quantity, total('=Qty*2'))).toEqual(['3', '6']);
	});

	it('keep their result for a bookmark that is missing, repeated or not only text', () => {
		const once = paragraph([{ text: '5' }], around('A', 0, 1));
		const withField = paragraph(
			[{ text: 'x' }, ...field({}, 'Q', { text: '3' })],
			around('B', 0, 3),
		);
		expect(recalculated(once, total('=A+Missing'))).toEqual(['0']);
		expect(recalculated(once, once, total('=A'))).toEqual(['0']);
		expect(recalculated(withField, total('=B'))).toEqual(['3', '0']);
	});

	it('read a value in several formats and never rewrite one', () => {
		const mixed = [{ text: '1' }, { text: '2', bold: true }];
		expect(
			recalculated(paragraph(field({ type: 'number' }, 'N', ...mixed)), total('=N+1')),
		).toEqual(['12', '13']);
		expect(
			recalculated(paragraph(field({ type: 'calculated', default: '=1+1' }, 'T', ...mixed))),
		).toEqual(['12']);
	});

	it('do not read a value with a tracked change', () => {
		const revised = [
			{ text: '1' },
			{ text: '2', revision: { type: 'insertion', id: '1', author: 'A' } } as TextRun,
		];
		expect(
			recalculated(paragraph(field({ type: 'number' }, 'N', ...revised)), total('=N+1')).at(-1),
		).toBe('0');
	});
});
