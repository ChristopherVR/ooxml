import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { TextRun } from '../model';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { markSpecs } from './schema-marks';
import { inlineNodeRun, runToInlineNodes } from './run-adapter';
import { fieldGuardPlugin } from './field-guard';
import { selectedField } from './field-atomic';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', attrs: { id: { default: '' } } },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});

const simpleField: TextRun[] = [
	{ text: 'Ann', field: { instr: 'MERGEFIELD FirstName', simple: true }, fieldInstanceId: 'p1:f0' },
];
const complexField: TextRun[] = [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ' MERGEFIELD FirstName ' },
	{ text: '', fieldChar: 'separate' },
	{ text: 'Ann', field: { instr: 'MERGEFIELD FirstName' } },
	{ text: '', fieldChar: 'end' },
];

/** `Name: <field> lives in City.` in a paragraph `p1`, with the editor's field guard. */
function editor(field: TextRun[], atomic = true) {
	const runs: TextRun[] = [{ text: 'Name: ', bold: true }, ...field, { text: ' lives in City.' }];
	const doc = schema.node(
		'doc',
		null,
		schema.node(
			'paragraph',
			{ id: 'p1' },
			runs.flatMap((run) => runToInlineNodes(run, schema)),
		),
	);
	const plugin = fieldGuardPlugin(() => atomic);
	let state = EditorState.create({ doc, plugins: [plugin] });
	const view = {
		get state() {
			return state;
		},
		editable: true,
		dispatch(tr: Transaction) {
			state = state.applyTransaction(tr).state;
		},
	} as unknown as EditorView;
	const start = 1 + 'Name: '.length;
	const size = field.length === 1 ? 3 : 7;
	return {
		view,
		field: { from: start, to: start + size },
		/** Where the result text starts. */
		result: field.length === 1 ? start : start + 3,
		/** Puts the selection at `anchor..head`, as a click or a drag does. */
		select(anchor: number, head = anchor) {
			view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, anchor, head)));
			return [state.selection.anchor, state.selection.head];
		},
		key(key: string) {
			const event = { key, shiftKey: false, altKey: false, ctrlKey: false, metaKey: false };
			return plugin.props.handleKeyDown!.call(plugin, view, event as KeyboardEvent);
		},
		type(text: string) {
			const { from, to } = state.selection;
			const handled = plugin.props.handleTextInput!.call(plugin, view, from, to, text, () =>
				state.tr.insertText(text, from, to),
			);
			if (!handled) view.dispatch(state.tr.insertText(text, from, to));
		},
		runs: () => {
			const runs: TextRun[] = [];
			state.doc.firstChild!.forEach((node) => runs.push(inlineNodeRun(node)!));
			return runs;
		},
	};
}

describe.each([
	['simple', simpleField],
	['complex', complexField],
])('atomic %s field', (_kind, field) => {
	it('selects the whole field for a caret placed in its result', () => {
		const word = editor(field);
		expect(word.select(word.result + 2)).toEqual([word.field.from, word.field.to]);
	});

	it('grows a range that cuts the field to cover it, in its direction', () => {
		const word = editor(field);
		expect(word.select(2, word.result + 1)).toEqual([2, word.field.to]);
		expect(word.select(word.field.to + 3, word.field.to - 1)).toEqual([
			word.field.to + 3,
			word.field.from,
		]);
	});

	it('replaces the whole field with typed text formatted as the text before it', () => {
		const word = editor(field);
		word.select(word.result + 1);
		word.type('Z');
		expect(word.view.state.doc.textContent).toBe('Name: Z lives in City.');
		expect(word.runs().some((run) => run.field || run.fieldChar || run.fieldInstanceId)).toBe(
			false,
		);
		expect(word.runs()[0]).toMatchObject({ text: 'Name: Z', bold: true });
	});

	it('selects the field on Backspace after it and deletes it whole on the next', () => {
		const word = editor(field);
		word.select(word.field.to);
		expect(word.key('Backspace')).toBe(true);
		expect(word.view.state.selection).toMatchObject({ from: word.field.from, to: word.field.to });
		expect(word.key('Backspace')).toBe(true);
		expect(word.view.state.doc.textContent).toBe('Name:  lives in City.');
		expect(word.runs().some((run) => run.field || run.fieldChar)).toBe(false);
	});

	it('selects the field on Delete before it', () => {
		const word = editor(field);
		word.select(word.field.from);
		expect(word.key('Delete')).toBe(true);
		expect(word.view.state.selection).toMatchObject({ from: word.field.from, to: word.field.to });
	});

	it('collapses a selected field beside it with Left and Right', () => {
		const word = editor(field);
		word.select(word.result + 1);
		expect(word.key('ArrowRight')).toBe(true);
		expect(word.view.state.selection).toMatchObject({ from: word.field.to, to: word.field.to });
		word.select(word.result + 1);
		expect(word.key('ArrowLeft')).toBe(true);
		expect(word.view.state.selection).toMatchObject({ from: word.field.from, to: word.field.from });
	});

	it('reports the selected field as the model names it', () => {
		const word = editor(field);
		word.select(word.result + 1);
		expect(selectedField(word.view.state)).toEqual({
			instruction: 'MERGEFIELD FirstName',
			paragraphId: 'p1',
			runIndex: 1,
			...(field === simpleField && { fieldInstanceId: 'p1:f0' }),
		});
		word.select(2);
		expect(selectedField(word.view.state)).toBeUndefined();
	});

	it('leaves the result editable without the option', () => {
		const word = editor(field, false);
		expect(word.select(word.result + 1)).toEqual([word.result + 1, word.result + 1]);
		expect(word.key('ArrowRight')).toBe(false);
		word.type('Z');
		expect(word.view.state.doc.textContent).toBe('Name: AZnn lives in City.');
		expect(
			word
				.runs()
				.filter((run) => run.field)
				.map((run) => run.text),
		).toEqual(['AZnn']);
	});
});
