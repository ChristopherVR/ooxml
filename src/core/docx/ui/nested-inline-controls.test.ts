// Inline controls nested in inline controls (`w:sdt` in a `w:sdt`'s runs) in the editor: every
// command on one keeps the others, a lock on an outer one holds for the text of an inner one, a new
// control goes inside those at the caret, and all of it survives a save.
import { Schema, type Node as ProseMirrorNode } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import type { ContentControl } from '../content-control-model';
import {
	chooseListItem,
	deleteToPlaceholder,
	toggleCheckboxControl,
	typeOverPlaceholder,
	updateControlProperties,
} from './content-control-commands';
import { contentControlPlugin } from './content-control-guard';
import { insertBoundControl, insertContentControl } from './content-control-insert';
import {
	controlAtSelection,
	controlsOf,
	controlSpans,
	markOfControls,
	outerControls,
	sharedControls,
} from './content-control-spans';
import { marksForRun } from './run-marks';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'text*', attrs: { contentControl: { default: null } } },
		text: {},
	},
	marks: markSpecs,
});
const control = (id: string, more: Partial<ContentControl> = {}): ContentControl => ({
	id,
	level: 'inline',
	kind: 'richText',
	...more,
});
type Piece = [text: string, ...chain: ContentControl[]];
const text = ([value, ...chain]: Piece) => {
	const mark = markOfControls(schema, chain);
	return schema.text(value, mark ? [mark] : []);
};
function state(pieces: Piece[], from = 1, to = from): EditorState {
	const doc = schema.node('doc', null, [schema.node('paragraph', null, pieces.map(text))]);
	return EditorState.create({
		doc,
		plugins: [contentControlPlugin()],
		selection: TextSelection.create(doc, from, to),
	});
}
/** The text with a bracket for each control: `[2:a[1:b]]`. */
function shape(doc: ProseMirrorNode): string {
	let out = '';
	let open: readonly ContentControl[] = [];
	const go = (chain: readonly ContentControl[]) => {
		const kept = sharedControls(open, chain).length;
		out += ']'.repeat(open.length - kept);
		for (const { id, showingPlaceholder } of chain.slice(kept))
			out += `[${/^\d$/.test(id) ? id : 'new'}${showingPlaceholder ? '?' : ''}:`;
		open = chain;
	};
	doc.descendants((node) => {
		if (!node.isText) return true;
		go(controlsOf(node));
		out += node.text;
		return false;
	});
	go([]);
	return out;
}
const applied = (before: EditorState, tr: Transaction | 'blocked' | undefined): string => {
	if (!tr || tr === 'blocked') return String(tr);
	return shape(before.apply(tr).doc);
};

const outer = control('2');
const box = control('1', { kind: 'checkbox', checked: false });
const list = control('1', {
	kind: 'dropDownList',
	items: [{ display: 'Red', value: 'r' }],
	showingPlaceholder: true,
});

describe('a control nested in another', () => {
	it('is spanned by the one around it, which spans both its texts', () => {
		const spans = controlSpans(state([['x'], ['ab', outer], ['cd', outer, box], ['e', outer]]).doc);
		expect(
			spans.map(({ control: { id }, from, to, outer: around }) => [id, from, to, around?.length]),
		).toEqual([
			['2', 2, 7, undefined],
			['1', 4, 6, 1],
		]);
	});
	it('starts a span of its own where the control around it is another', () => {
		const other = control('3');
		const spans = controlSpans(
			state([
				['a', outer, box],
				['b', other, box],
			]).doc,
		);
		expect(spans.map((span) => span.control.id)).toEqual(['2', '1', '3', '1']);
	});
	it('stays in it when it is ticked, picked, typed over or emptied', () => {
		const ticked = state([
			['a', outer],
			['☐', outer, box],
			['b', outer],
		]);
		expect(applied(ticked, toggleCheckboxControl(ticked, '1'))).toBe('[2:a[1:☒]b]');
		const picked = state([
			['a', outer],
			['Choose', outer, list],
		]);
		expect(applied(picked, chooseListItem(picked, '1', 0))).toBe('[2:a[1:Red]]');
		const shown = control('1', { showingPlaceholder: true });
		const typed = state(
			[
				['a', outer],
				['Click', outer, shown],
			],
			2,
		);
		expect(applied(typed, typeOverPlaceholder(typed, 2, 'z'))).toBe('[2:a[1:z]]');
		const emptied = state(
			[
				['a', outer],
				['b', outer, control('1')],
				['c', outer],
			],
			2,
			3,
		);
		expect(applied(emptied, deleteToPlaceholder(emptied, 'forward'))).toBe(
			'[2:a[1?:Click or tap here to enter text.]c]',
		);
	});
	it('leaves text typed beside it in the control around it', () => {
		const before = state([
			['a', outer],
			['☐', outer, box],
			['b', outer],
		]);
		expect(applied(before, typeOverPlaceholder(before, 3, 'z'))).toBe('[2:a[1:☐]zb]');
	});
	it('lets the properties of either be changed on all its text', () => {
		const before = state(
			[
				['a', outer],
				['bc', outer, box],
				['d', outer],
			],
			2,
		);
		const around = controlSpans(before.doc)[0]!;
		const after = before.apply(updateControlProperties(before, around, { ...outer, tag: 'T' }));
		expect(shape(after.doc)).toBe('[2:a[1:bc]d]');
		after.doc.firstChild!.forEach((node) => expect(controlsOf(node)[0]?.tag).toBe('T'));
	});
	it('is found at its own edge, and the one around it elsewhere', () => {
		const pieces: Piece[] = [
			['ab', outer],
			['cd', outer, box],
			['ef', outer],
		];
		const at = (pos: number) => controlAtSelection(state(pieces, pos))?.control.id;
		expect([1, 2, 3, 4, 5, 6, 7].map(at)).toEqual(['2', '2', '1', '1', '1', '2', '2']);
	});
});

describe('locks of nested controls', () => {
	const type = (before: EditorState, pos: number) => {
		const mark = before.doc.resolve(pos).marks();
		return before.apply(before.tr.insert(pos, schema.text('z', mark))).doc.textContent;
	};
	it('holds the text of an inner control by the lock of an outer one', () => {
		const locked = control('2', { lock: 'contentLocked' });
		const before = state([
			['ab', locked],
			['cd', locked, control('1')],
			['ef', locked],
		]);
		expect(type(before, 4)).toBe('abcdef');
		expect(
			toggleCheckboxControl(
				state([
					['a', locked],
					['☐', locked, box],
				]),
				'1',
			),
		).toBeUndefined();
	});
	it('leaves the controls in a locked group to their own locks', () => {
		const group = control('2', { kind: 'group', lock: 'contentLocked' });
		const before = state([
			['ab', group],
			['cd', group, control('1')],
			['ef', group],
		]);
		expect(type(before, 4)).toBe('abczdef');
		expect(type(before, 2)).toBe('abcdef');
	});
	it('keeps an outer control that may not be deleted with all it holds', () => {
		const locked = control('2', { lock: 'sdtLocked' });
		const before = state([['x'], ['ab', locked, control('1')], ['y']]);
		expect(before.apply(before.tr.delete(2, 4)).doc.textContent).toBe('xaby');
	});
});

describe('inserting a control', () => {
	const prompt = 'Click or tap here to enter text.';
	const insert = (before: EditorState, kind: Parameters<typeof insertContentControl>[1]) =>
		applied(before, insertContentControl(before, kind));
	it('goes in the rich text control at the caret, before or after what it holds', () => {
		expect(insert(state([['ab', outer]], 2), 'text')).toBe(`[2:a[new?:${prompt}]b]`);
		// Text typed at its end goes in it, and so does a control.
		expect(insert(state([['ab', outer], ['c']], 3), 'checkbox')).toBe('[2:ab[new:☐]]c');
	});
	it('takes the place of the placeholder of the control around it', () => {
		const shown = control('2', { showingPlaceholder: true });
		expect(insert(state([['Click', shown]], 3), 'text')).toBe(`[2:[new?:${prompt}]]`);
		expect(insert(state([['Click', shown]], 1, 6), 'text')).toBe(`[2:[new?:${prompt}]]`);
	});
	it('goes around selected text inside its control, and around the controls in it', () => {
		expect(insert(state([['abcd', outer]], 2, 4), 'richText')).toBe('[2:a[new:bc]d]');
		expect(insert(state([['a'], ['b', outer], ['c']], 1, 4), 'richText')).toBe('[new:a[2:b]c]');
		const inner = state(
			[
				['a', outer],
				['b', outer, control('1')],
				['c', outer],
			],
			1,
			4,
		);
		expect(insert(inner, 'richText')).toBe('[2:[new:a[1:b]c]]');
	});
	it('is refused where it would cut a control or break its kind', () => {
		expect(insert(state([['ab', outer], ['cd']], 2, 4), 'richText')).toBe('undefined');
		expect(insert(state([['a'], ['b', outer]], 1, 3), 'text')).toBe('undefined');
		const plain = control('2', { kind: 'text' });
		expect(insert(state([['ab', plain]], 2), 'checkbox')).toBe('undefined');
		const locked = control('2', { lock: 'contentLocked' });
		expect(insert(state([['ab', locked]], 2), 'checkbox')).toBe('undefined');
		const kept = control('2', { lock: 'sdtLocked' });
		expect(insert(state([['a'], ['b', kept], ['c']], 1, 4), 'checkbox')).toBe('undefined');
	});
	it('goes beside a plain text control at whose end the caret is', () => {
		const plain = control('2', { kind: 'text' });
		expect(insert(state([['ab', plain]], 3), 'checkbox')).toBe('[2:ab][new:☐]');
	});
	it('puts a document property in the control at the caret too', () => {
		const before = state([['ab', outer]], 2);
		expect(applied(before, insertBoundControl(before, control('5'), 'Ada', ''))).toBe(
			'[2:a[5:Ada]b]',
		);
	});
});

describe('what a page or a peer can put around a control', () => {
	it('is read only where it is a control, and to a bounded depth', () => {
		expect(outerControls('{')).toEqual([]);
		expect(outerControls('{"id":"1"}')).toEqual([]);
		expect(outerControls('[{"id":"1","kind":"text"},5,null,{"id":2}]')).toEqual([
			{ id: '1', kind: 'text', level: 'inline' },
		]);
		expect(outerControls(JSON.stringify(Array.from({ length: 5000 }, () => outer)))).toHaveLength(
			32,
		);
	});
	it('agrees with the mark a run is given', () => {
		const run = { text: 'a', contentControl: box, outerContentControls: [outer] };
		const mark = marksForRun(run, schema).find(({ type }) => type.name === 'contentControl')!;
		expect(markOfControls(schema, [outer, box])!.eq(mark)).toBe(true);
	});
});
