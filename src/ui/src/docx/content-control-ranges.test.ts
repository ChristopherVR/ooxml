// @vitest-environment jsdom
// Typing, deleting and pasting over a column and over the matches of a search, where one of the
// ranges is in a content control: protection, Track Changes and Undo hold for the others.
import { deleteSelection } from 'prosemirror-commands';
import { history, undo } from 'prosemirror-history';
import { Fragment, Slice } from 'prosemirror-model';
import { EditorState, SelectionRange, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import type { ContentControl, DocumentProtection } from 'ooxml-core/docx';
import {
	contentControlPlugin,
	editRestrictionPlugin,
	collectRevisionRanges,
	formFieldGuardPlugin,
	insertContentControl,
	rejectRevisionRange,
	toggleCheckboxControl,
} from 'ooxml-core/docx/ui';
import { afterEach, describe, expect, it } from 'vitest';
import { acceptAllChanges, rejectAllChanges } from './review-commands';
import { matchSelection } from './match-selection';
import { schema } from './schema';
import { fromRanges } from './table-cell-selection';
import { REMOTE_TRANSACTION_META, trackChangesPlugin } from './track-changes-mode';

afterEach(() => document.body.replaceChildren());

type Cell = string | { text: string; showing?: true };
const plain = 'plain';
const filled: Cell = { text: 'abc' };
const prompt: Cell = { text: 'Enter', showing: true };
const control = (showing?: true): ContentControl => ({
	id: '7',
	level: 'cell',
	kind: 'text',
	placeholderText: 'Enter',
	...(showing && { showingPlaceholder: true }),
});

interface Options {
	protection?: DocumentProtection;
	tracked?: boolean;
}

/** A table of one column. */
function open(cells: readonly Cell[], { protection, tracked = false }: Options = {}) {
	const rows = cells.map((cell, index) => {
		const text = typeof cell === 'string' ? cell : cell.text;
		const paragraph = schema.nodes.paragraph.create({ id: `p${index}` }, schema.text(text));
		const attrs = typeof cell === 'string' ? null : { contentControl: control(cell.showing) };
		return schema.nodes.tableRow.create(null, schema.nodes.tableCell.create(attrs, paragraph));
	});
	const doc = schema.node('doc', null, [
		schema.nodes.table.create({ id: 't' }, rows),
		schema.nodes.paragraph.create({ id: 'end' }),
	]);
	const host = document.createElement('div');
	document.body.append(host);
	return new EditorView(host, {
		state: EditorState.create({
			doc,
			plugins: [
				history(),
				contentControlPlugin(),
				formFieldGuardPlugin(() => protection),
				editRestrictionPlugin(
					() => protection,
					() => undefined,
				),
				trackChangesPlugin(
					() => 'Ada',
					() => tracked,
				),
			],
		}),
	});
}

/** Selects the text of every cell, as a column or as the matches of a search. */
function select(view: EditorView, as: 'column' | 'matches'): void {
	const { doc } = view.state;
	const ranges: { from: number; to: number }[] = [];
	doc.descendants((node, pos) => {
		if (node.isTextblock && node.content.size)
			ranges.push({ from: pos + 1, to: pos + 1 + node.content.size });
	});
	const selection =
		as === 'matches'
			? matchSelection(doc, ranges)
			: fromRanges(
					ranges.map(({ from, to }) => new SelectionRange(doc.resolve(from), doc.resolve(to))),
					doc,
				);
	view.dispatch(view.state.tr.setSelection(selection));
}

const actions = {
	type(view: EditorView) {
		const { from, to } = view.state.selection;
		const ordinary = () => view.state.tr.insertText('x');
		if (!view.someProp('handleTextInput', (run) => run(view, from, to, 'x', ordinary)))
			view.dispatch(ordinary());
	},
	delete(view: EditorView) {
		const event = new KeyboardEvent('keydown', { key: 'Delete' });
		if (!view.someProp('handleKeyDown', (run) => run(view, event)))
			deleteSelection(view.state, view.dispatch);
	},
	paste(view: EditorView) {
		const slice = new Slice(Fragment.from(schema.text('new')), 0, 0);
		const event = new Event('paste') as ClipboardEvent;
		if (!view.someProp('handlePaste', (run) => run(view, event, slice, false)))
			view.dispatch(view.state.tr.replaceSelection(slice));
	},
};
type Action = keyof typeof actions;

/** The text of each cell: `+` before inserted text, `-` before deleted. */
function cells(view: EditorView): string[] {
	const found: string[] = [];
	view.state.doc.descendants((node) => {
		if (node.type.name !== 'tableCell') return true;
		let text = '';
		node.descendants((child) => {
			const names = child.marks.map((mark) => mark.type.name);
			if (child.isText)
				text += `${names.includes('insertion') ? '+' : ''}${names.includes('deletion') ? '-' : ''}${child.text}`;
		});
		found.push(text);
		return false;
	});
	return found;
}
const showsPlaceholder = (view: EditorView) => {
	let showing: boolean | undefined;
	view.state.doc.descendants((node) => {
		const held = node.attrs.contentControl as ContentControl | null | undefined;
		if (held) showing = Boolean(held.showingPlaceholder);
	});
	return showing;
};

describe.each(['column', 'matches'] as const)('a %s with a content control', (as) => {
	const protections: DocumentProtection[] = [
		{ edit: 'forms', enforced: true },
		{ edit: 'readOnly', enforced: true },
		{ edit: 'comments', enforced: true },
	];
	it.each(
		protections.flatMap((protection) =>
			(['type', 'delete', 'paste'] as const).flatMap((action) =>
				[
					[filled, plain],
					[plain, filled],
					[prompt, plain],
				].map((content) => ({ protection, action, content })),
			),
		),
	)(
		'changes nothing where the other cells are protected: %j',
		({ protection, action, content }) => {
			const view = open(content, { protection });
			select(view, as);
			const before = view.state.doc;
			actions[action](view);
			expect(view.state.doc.eq(before)).toBe(true);
			view.destroy();
		},
	);

	it('still empties the controls of a form when nothing else is selected', () => {
		const view = open([filled], { protection: { edit: 'forms', enforced: true } });
		select(view, as);
		actions.delete(view);
		expect(cells(view)).toEqual(['Enter']);
		view.destroy();
	});

	it.each<[Action, Cell[], string[]]>([
		['type', [prompt, plain], ['x', '']],
		['type', [plain, filled], ['x', 'Enter']],
		['delete', [filled, plain], ['Enter', '']],
		['delete', [plain, filled], ['', 'Enter']],
		['paste', [prompt, plain], ['new', '']],
		['paste', [plain, prompt], ['new', 'Enter']],
	])('%s over %j changes every cell, as one step', (action, content, expected) => {
		const view = open(content);
		select(view, as);
		const before = view.state.doc;
		actions[action](view);
		expect(cells(view)).toEqual(expected);
		undo(view.state, view.dispatch);
		expect(view.state.doc.eq(before)).toBe(true);
		view.destroy();
	});

	it.each<[Action, Cell[], string[]]>([
		['delete', [filled, plain], ['-abc', '-plain']],
		['delete', [plain, filled], ['-plain', '-abc']],
		['type', [prompt, plain], ['+x', '-plain']],
		['paste', [prompt, plain], ['+new', '-plain']],
	])('%s over %j is recorded with Track Changes, as one step', (action, content, expected) => {
		const view = open(content, { tracked: true });
		select(view, as);
		const before = view.state.doc;
		actions[action](view);
		expect(cells(view)).toEqual(expected);
		expect(showsPlaceholder(view)).toBe(false);
		undo(view.state, view.dispatch);
		expect(view.state.doc.eq(before)).toBe(true);
		view.destroy();
	});
});

describe('one content control', () => {
	const selectFirst = (view: EditorView) => {
		const at = 4;
		const size = view.state.doc.resolve(at).parent.content.size;
		const selection = TextSelection.create(view.state.doc, at, at + size);
		view.dispatch(view.state.tr.setSelection(selection));
	};

	it('is recorded when its cell is emptied and when it is filled in', () => {
		const emptied = open([filled], { tracked: true });
		selectFirst(emptied);
		actions.delete(emptied);
		expect(cells(emptied)).toEqual(['-abc']);
		expect(showsPlaceholder(emptied)).toBe(false);
		const typed = open([prompt], { tracked: true });
		selectFirst(typed);
		actions.type(typed);
		expect(cells(typed)).toEqual(['+x']);
		expect(showsPlaceholder(typed)).toBe(false);
		emptied.destroy();
		typed.destroy();
	});

	it('is recorded in a protected form too, and when all of its text has a comment', () => {
		const form = open([filled], {
			tracked: true,
			protection: { edit: 'forms', enforced: true },
		});
		selectFirst(form);
		actions.delete(form);
		expect(cells(form)).toEqual(['-abc']);
		form.destroy();
		const commented = open([prompt], { tracked: true });
		selectFirst(commented);
		const { from, to } = commented.state.selection;
		const comment = schema.marks.comment.create({ ids: ['1'] });
		commented.dispatch(commented.state.tr.addMark(from, to, comment));
		actions.type(commented);
		expect(cells(commented)).toEqual(['+x']);
		commented.destroy();
	});

	it('keeps a control in the cell, unless temporary, while its deleted text is there', () => {
		const nested = (temporary: boolean) => {
			const view = open([filled], { tracked: true });
			const inner: ContentControl = { id: '8', level: 'block', kind: 'richText', temporary };
			view.updateState(
				view.state.apply(
					view.state.tr
						.setNodeAttribute(3, 'contentControl', inner)
						.setMeta(REMOTE_TRANSACTION_META, true),
				),
			);
			selectFirst(view);
			actions.delete(view);
			expect(cells(view)).toEqual(['-abc']);
			const held = view.state.doc.nodeAt(3)?.attrs.contentControl;
			view.destroy();
			return held;
		};
		expect(nested(false)).toMatchObject({ id: '8' });
		expect(nested(true)).toBeNull();
	});

	const cellControl = (view: EditorView): ContentControl =>
		view.state.doc.nodeAt(2)!.attrs.contentControl;
	const resolveAll = { accept: acceptAllChanges, reject: rejectAllChanges };

	it.each([
		['accept', ['']],
		['reject', ['abc']],
	] as const)('shows its placeholder once its deleted text is gone: %s', (mode, [text]) => {
		const view = open([filled], { tracked: true });
		selectFirst(view);
		actions.delete(view);
		resolveAll[mode](view);
		expect(cells(view)).toEqual([text || 'Enter']);
		expect(cellControl(view)).toEqual({
			...control(),
			...(mode === 'accept' && { showingPlaceholder: true }),
		});
		view.destroy();
	});

	it.each([
		['accept', 'x'],
		['reject', 'Enter'],
	] as const)('has its placeholder again when what was typed is rejected: %s', (mode, text) => {
		const view = open([prompt], { tracked: true });
		selectFirst(view);
		actions.type(view);
		resolveAll[mode](view);
		expect(cells(view)).toEqual([text]);
		expect(cellControl(view)).toEqual(control(mode === 'reject' ? true : undefined));
		view.destroy();
	});

	const box: ContentControl = { id: '7', level: 'cell', kind: 'checkbox', checked: false };
	const openBox = () => {
		const view = open([{ text: '\u2610' }], { tracked: true });
		view.updateState(
			view.state.apply(
				view.state.tr
					.setNodeAttribute(2, 'contentControl', box)
					.setMeta(REMOTE_TRANSACTION_META, true),
			),
		);
		return view;
	};
	const toggle = (view: EditorView) => view.dispatch(toggleCheckboxControl(view.state, '7')!);

	it.each([
		['accept', true, '\u2612'],
		['reject', false, '\u2610'],
	] as const)('has the tick of the text that is left: %s', (mode, checked, text) => {
		const view = openBox();
		toggle(view);
		expect(cellControl(view).checked).toBe(true);
		resolveAll[mode](view);
		expect(cells(view)).toEqual([text]);
		expect(cellControl(view)).toEqual({ ...box, checked });
		view.destroy();
	});

	it('keeps what it was before the first of several edits', () => {
		const view = openBox();
		for (let times = 0; times < 3; times++) toggle(view);
		expect(cellControl(view).checked).toBe(true);
		rejectAllChanges(view);
		expect(cellControl(view)).toEqual(box);
		view.destroy();
	});

	it('keeps its state until the last of its changes is resolved', () => {
		const view = openBox();
		toggle(view);
		const [first] = collectRevisionRanges(view.state.doc);
		rejectRevisionRange(view, first!);
		expect(cellControl(view).checked).toBe(true);
		rejectRevisionRange(view, collectRevisionRanges(view.state.doc)[0]!);
		expect(cellControl(view)).toEqual(box);
		view.destroy();
	});

	it('takes the control of a paragraph with its deleted text', () => {
		for (const mode of ['accept', 'reject'] as const) {
			const view = open([filled], { tracked: true });
			const inner: ContentControl = { id: '8', level: 'block', kind: 'richText' };
			view.updateState(
				view.state.apply(
					view.state.tr
						.setNodeAttribute(3, 'contentControl', inner)
						.setMeta(REMOTE_TRANSACTION_META, true),
				),
			);
			selectFirst(view);
			actions.delete(view);
			resolveAll[mode](view);
			expect(view.state.doc.nodeAt(3)?.attrs.contentControl).toEqual(
				mode === 'reject' ? inner : null,
			);
			view.destroy();
		}
	});

	it('cannot be added to the protected text of a form', () => {
		const view = open([plain], { protection: { edit: 'forms', enforced: true } });
		selectFirst(view);
		const before = view.state.doc;
		view.dispatch(insertContentControl(view.state, 'text')!);
		expect(view.state.doc.eq(before)).toBe(true);
		view.destroy();
	});
});
