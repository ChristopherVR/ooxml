import { describe, expect, it } from 'vitest';
import { Schema, type Node } from 'prosemirror-model';
import { EditorState, Selection, SelectionRange, type Transaction } from 'prosemirror-state';
import type { ContentControl, TextRun } from '../model';
import { contentControlPlugin } from './content-control-guard';
import { insertContentControl } from './content-control-insert';
import { editControlRanges } from './content-control-ranges';
import { controlSpans } from './content-control-spans';
import { runToInlineNodes } from './run-adapter';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: {
			content: 'inline*',
			attrs: { contentControl: { default: null } },
			toDOM: () => ['p', 0],
		},
		text: { group: 'inline' },
	},
	marks: markSpecs,
});

class Parts extends Selection {
	constructor(doc: Node, parts: readonly (readonly [number, number])[]) {
		const ranges = parts.map(
			([from, to]) => new SelectionRange(doc.resolve(from), doc.resolve(to)),
		);
		super(ranges[0]!.$from, ranges[0]!.$to, ranges);
	}
	override eq(other: Selection): boolean {
		return other === this;
	}
	override map(doc: Node): Selection {
		return Selection.atStart(doc);
	}
	override toJSON(): object {
		return {};
	}
}

const control = (id: string, extra: Partial<ContentControl> = {}): ContentControl => ({
	id,
	level: 'inline',
	kind: 'text',
	placeholderText: 'Enter',
	...extra,
});
const prompt = (id: string): TextRun => ({
	text: 'Enter',
	contentControl: control(id, { showingPlaceholder: true }),
});
/** One paragraph for each run, the whole text of every one selected. */
const column = (...runs: TextRun[]) => {
	const doc = schema.node(
		'doc',
		null,
		runs.map((run) => schema.node('paragraph', null, runToInlineNodes(run, schema))),
	);
	const parts: [number, number][] = [];
	doc.forEach((node, offset) => parts.push([offset + 1, offset + node.nodeSize - 1]));
	const state = EditorState.create({ doc, plugins: [contentControlPlugin()] });
	return state.apply(state.tr.setSelection(new Parts(doc, parts)));
};
const edit = (state: EditorState, text: string) => editControlRanges(state, text);
const shown = (result: Transaction | 'blocked' | undefined) => {
	const { doc } = result as Transaction;
	return [
		doc.children.map((node) => node.textContent),
		controlSpans(doc).map(({ control: held }) => [held.id, Boolean(held.showingPlaceholder)]),
	];
};

describe('editing several ranges with content controls', () => {
	it('types in the first placeholder and keeps the others', () => {
		expect(shown(edit(column(prompt('1'), prompt('2'), { text: 'c' }), 'x'))).toEqual([
			['x', 'Enter', ''],
			[
				['1', false],
				['2', true],
			],
		]);
	});

	it('brings back the placeholder of each control it empties', () => {
		const filled = (id: string) => ({ text: 'abc', contentControl: control(id) });
		expect(shown(edit(column({ text: 'a' }, filled('1'), filled('2')), ''))).toEqual([
			['', 'Enter', 'Enter'],
			[
				['1', true],
				['2', true],
			],
		]);
	});

	it.each(['checkbox', 'dropDownList'] as const)('types nothing over a %s', (kind) => {
		const choice = { text: 'abc', contentControl: control('1', { kind }) };
		expect(edit(column(choice, { text: 'b' }), 'x')).toBe('blocked');
		expect(edit(column({ text: 'b' }, choice), 'x')).toBe('blocked');
	});

	it('changes nothing when a part of it is locked', () => {
		const locked = { text: 'abc', contentControl: control('1', { lock: 'contentLocked' }) };
		const state = column(prompt('2'), locked);
		const inside = state.apply(
			state.tr.setSelection(
				new Parts(state.doc, [
					[1, 6],
					[9, 10],
				]),
			),
		);
		const typed = edit(inside, 'x') as Transaction;
		expect(inside.applyTransaction(typed).transactions).toEqual([]);
	});

	it('puts no new control in place of several ranges', () => {
		expect(insertContentControl(column({ text: 'a' }, { text: 'b' }), 'text')).toBeUndefined();
	});

	it('leaves text without controls to ordinary editing', () => {
		expect(edit(column({ text: 'a' }, { text: 'b' }), 'x')).toBeUndefined();
	});
});
