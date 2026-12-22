import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import type { DocumentProtection, PermissionRange } from '../model';
import {
	editRestrictionOf,
	editRestrictionPlugin,
	editableRanges,
	forcesTrackChanges,
	locksStories,
	permissionRanges,
	rangeAllows,
	setEditableRegion,
} from './edit-restriction';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'paragraph+',
			attrs: { trackChanges: { default: false }, commentThreads: { default: '[]' } },
		},
		paragraph: {
			content: 'text*',
			attrs: { id: { default: '' }, permissions: { default: null } },
			toDOM: () => ['p', 0],
		},
		text: {},
	},
	marks: { comment: { attrs: { ids: { default: [] } } }, bold: {} },
});

const everyone = (from: number, to: number, id = '1'): PermissionRange => ({
	id,
	group: 'everyone',
	from,
	to,
});

/** "hello world" with "world" editable by everyone, and a second paragraph that is not editable. */
function start(protection: DocumentProtection | undefined, user = 'Ann') {
	const doc = schema.node('doc', null, [
		schema.node(
			'paragraph',
			{ id: 'a', permissions: [everyone(6, 11)] },
			schema.text('hello world'),
		),
		schema.node('paragraph', { id: 'b' }, schema.text('locked')),
	]);
	return EditorState.create({
		doc,
		schema,
		plugins: [
			editRestrictionPlugin(
				() => protection,
				() => user,
			),
		],
	});
}
const protectedBy = (edit: DocumentProtection['edit']): DocumentProtection => ({
	edit,
	enforced: true,
});
/** Position of the character at offset `n` of the first paragraph. */
const at = (n: number) => 1 + n;
const textOf = (state: EditorState) => state.doc.textContent;

describe('edit restriction guard', () => {
	it('knows which protections it enforces', () => {
		expect(editRestrictionOf(protectedBy('readOnly'))).toBe('readOnly');
		expect(editRestrictionOf(protectedBy('forms'))).toBeUndefined();
		expect(editRestrictionOf({ edit: 'readOnly', enforced: false })).toBeUndefined();
		expect(forcesTrackChanges(protectedBy('trackedChanges'))).toBe(true);
		expect(locksStories(protectedBy('comments'))).toBe(true);
		expect(locksStories(protectedBy('trackedChanges'))).toBe(false);
	});

	it('read only: blocks edits outside editable ranges and allows them inside', () => {
		const state = start(protectedBy('readOnly'));
		expect(textOf(state.applyTransaction(state.tr.insertText('X', at(1))).state)).toBe(
			textOf(state),
		);
		expect(textOf(state.applyTransaction(state.tr.delete(14, 16)).state)).toBe(textOf(state));
		const typed = state.applyTransaction(state.tr.insertText('big ', at(6))).state;
		expect(textOf(typed)).toBe('hello big worldlocked');
		const deleted = state.applyTransaction(state.tr.delete(at(6), at(11))).state;
		expect(textOf(deleted)).toBe('hello locked');
	});

	it('read only: the editable range follows the text, and a range cannot be left by an edit', () => {
		let state = start(protectedBy('readOnly'));
		state = state.applyTransaction(state.tr.insertText('ab', at(8))).state;
		expect(editableRanges(state, 'Ann')).toEqual([
			expect.objectContaining({ from: at(6), to: at(13) }),
		]);
		expect(state.doc.firstChild!.attrs.permissions).toEqual([everyone(6, 13)]);
		const across = state.tr.delete(at(3), at(8));
		expect(textOf(state.applyTransaction(across).state)).toBe(textOf(state));
	});

	it('read only: only the exceptions of the current user count', () => {
		const doc = schema.node('doc', null, [
			schema.node(
				'paragraph',
				{ permissions: [{ id: '1', user: 'bob@example.com', from: 0, to: 5 }] },
				schema.text('hello'),
			),
		]);
		const make = (user: string) =>
			EditorState.create({
				doc,
				plugins: [
					editRestrictionPlugin(
						() => protectedBy('readOnly'),
						() => user,
					),
				],
			});
		const edit = (state: EditorState) =>
			textOf(state.applyTransaction(state.tr.insertText('X', 1)).state);
		expect(edit(make('Bob@example.com'))).toBe('Xhello');
		expect(edit(make('Ann'))).toBe('hello');
	});

	it('comments only: allows comment marks and threads but not text edits', () => {
		const state = start(protectedBy('comments'));
		const mark = schema.marks.comment!.create({ ids: ['c1'] });
		const commented = state.applyTransaction(state.tr.addMark(at(0), at(5), mark));
		expect(commented.state.doc.firstChild!.firstChild!.marks).toHaveLength(1);
		const thread = state.applyTransaction(
			state.tr.setDocAttribute('commentThreads', '[{"id":"c1"}]'),
		);
		expect(thread.state.doc.attrs.commentThreads).toBe('[{"id":"c1"}]');
		const bold = state.applyTransaction(
			state.tr.addMark(at(0), at(5), schema.marks.bold!.create()),
		);
		expect(bold.state.doc.firstChild!.firstChild!.marks).toHaveLength(0);
		expect(textOf(state.applyTransaction(state.tr.insertText('X', at(1))).state)).toBe(
			textOf(state),
		);
		expect(textOf(state.applyTransaction(state.tr.insertText('X', at(7))).state)).toContain(
			'wXorld',
		);
	});

	it('tracked changes only: keeps Track Changes from being turned off', () => {
		let state = start(protectedBy('trackedChanges'));
		state = state.applyTransaction(state.tr.setDocAttribute('trackChanges', true)).state;
		expect(state.doc.attrs.trackChanges).toBe(true);
		expect(
			state.applyTransaction(state.tr.setDocAttribute('trackChanges', false)).state.doc.attrs
				.trackChanges,
		).toBe(true);
		expect(textOf(state.applyTransaction(state.tr.insertText('X', at(1))).state)).toContain(
			'hXello',
		);
	});

	it('does nothing while no restriction is enforced or for selection-only changes', () => {
		const state = start(undefined);
		expect(textOf(state.applyTransaction(state.tr.insertText('X', at(1))).state)).toContain(
			'hXello',
		);
		const guarded = start(protectedBy('readOnly'));
		const moved = guarded.applyTransaction(
			guarded.tr.setSelection(TextSelection.create(guarded.doc, 2)),
		).state;
		expect(moved.selection.from).toBe(2);
	});
});

describe('exceptions', () => {
	it('adds and removes an editable region for the selection', () => {
		const state = start(undefined);
		const added = setEditableRegion(state, true, at(0), at(5));
		if (!('tr' in added)) throw new Error('expected a transaction');
		const after = state.applyTransaction(added.tr).state;
		expect(after.doc.firstChild!.attrs.permissions).toEqual([
			{ id: '2', group: 'everyone', from: 0, to: 5 },
			everyone(6, 11),
		]);
		const removed = setEditableRegion(after, false, at(8), at(10));
		if (!('tr' in removed)) throw new Error('expected a transaction');
		const split = after.applyTransaction(removed.tr).state;
		expect(split.doc.firstChild!.attrs.permissions).toEqual([
			{ id: '2', group: 'everyone', from: 0, to: 5 },
			{ id: '1', group: 'everyone', from: 6, to: 8 },
			{ id: '3', group: 'everyone', from: 10, to: 11 },
		]);
	});

	it('divides a range that goes on into another paragraph where the selection changes it', () => {
		const doc = schema.node('doc', null, [
			schema.node(
				'paragraph',
				{ permissions: [{ ...everyone(0, 5), toNext: true }] },
				schema.text('hello'),
			),
			schema.node(
				'paragraph',
				{ permissions: [{ ...everyone(0, 4), fromPrevious: true }] },
				schema.text('more'),
			),
		]);
		const state = EditorState.create({
			doc,
			plugins: [
				editRestrictionPlugin(
					() => undefined,
					() => undefined,
				),
			],
		});
		const result = setEditableRegion(state, false, 2, 4);
		if (!('tr' in result)) throw new Error('expected a transaction');
		const after = state.applyTransaction(result.tr).state.doc;
		const [first, second] = [after.child(0), after.child(1)].map(
			(node) => node.attrs.permissions as PermissionRange[],
		);
		expect(first!.map(({ from, to }) => [from, to])).toEqual([
			[0, 1],
			[3, 5],
		]);
		expect(second!.map(({ from, to }) => [from, to])).toEqual([[0, 4]]);
		const all = [...first!, ...second!];
		expect(all.some((range) => range.toNext || range.fromPrevious)).toBe(false);
		expect(new Set(all.map(({ id }) => id)).size).toBe(3);
		expect(all.map(({ id }) => id)).not.toContain('1');
		expect(setEditableRegion(state, true, 3, 3)).toEqual({ error: 'empty' });
	});

	it('keeps an exception for a person beside the one for everyone', () => {
		const state = start(undefined);
		const result = setEditableRegion(state, true, at(8), at(11), { user: 'bob@example.com' });
		if (!('tr' in result)) throw new Error('expected a transaction');
		const after = state.applyTransaction(result.tr).state;
		expect(after.doc.firstChild!.attrs.permissions).toEqual([
			everyone(6, 11),
			{ id: '2', user: 'bob@example.com', from: 8, to: 11 },
		]);
		const off = setEditableRegion(after, false, at(0), at(11));
		if (!('tr' in off)) throw new Error('expected a transaction');
		expect(after.applyTransaction(off.tr).state.doc.firstChild!.attrs.permissions).toEqual([
			{ id: '2', user: 'bob@example.com', from: 8, to: 11 },
		]);
	});
});

describe('exceptions changed in the pane', () => {
	const change = (state: EditorState, on: boolean, from: number, to: number, user?: string) => {
		const result = setEditableRegion(state, on, from, to, user ? { user } : undefined);
		if (!('tr' in result)) throw new Error('expected a transaction');
		return state.applyTransaction(result.tr).state;
	};
	const permissions = (state: EditorState, index = 0) =>
		(state.doc.child(index).attrs.permissions ?? []) as PermissionRange[];

	it('never gives a new one the id of one that was removed', () => {
		const removed = change(start(undefined), false, at(0), at(11));
		expect(permissions(removed)).toEqual([]);
		const added = change(removed, true, at(0), at(5));
		expect(permissions(added)).toEqual([everyone(0, 5, '2')]);
		const again = change(change(added, false, at(0), at(5)), true, at(0), at(5));
		expect(permissions(again)).toEqual([everyone(0, 5, '3')]);
	});

	it('takes a name in other letter case as the same person', () => {
		const bob = change(start(undefined), true, at(0), at(3), 'Bob');
		const wider = change(bob, true, at(2), at(5), 'bob');
		expect(permissions(wider).filter(({ user }) => user)).toMatchObject([{ from: 0, to: 5 }]);
		expect(permissions(change(wider, false, at(0), at(5), 'BOB'))).toEqual([everyone(6, 11)]);
	});

	it('keeps an exception that Enter split when a word beside it is ticked', () => {
		const state = start(undefined);
		const split = state.applyTransaction(state.tr.split(at(8))).state;
		const ticked = change(split, true, at(0), at(2), 'Bob');
		const open = editableRanges(ticked, undefined).map(({ from, to }) =>
			ticked.doc.textBetween(from, to),
		);
		expect(open.join('')).toBe('world');
		expect(permissions(ticked)).toMatchObject([
			{ user: 'Bob', from: 0, to: 2 },
			{ group: 'everyone', from: 6, to: 8 },
		]);
	});
});

describe('who an exception is for', () => {
	it.each([
		[{ group: 'everyone' }, undefined, true],
		[{ group: 'none' }, { groups: ['none'] }, false],
		[{ group: 'editors' }, undefined, false],
		[{ group: 'editors' }, { groups: ['Editors'] }, true],
		[{ user: 'Bob' }, { groups: ['Bob'] }, false],
		[{ user: 'Bob' }, { names: ['bob'] }, true],
		[{ group: 'editors', user: 'Bob' }, { names: ['Bob'] }, false],
		[{ group: 'editors', user: 'Bob' }, { names: ['Bob'], groups: ['editors'] }, true],
		[{}, { names: ['Bob'] }, false],
	])('%j for %j: %s', (range, user, allowed) => {
		expect(rangeAllows(range, user)).toBe(allowed);
	});
});

describe('undo around an exception', () => {
	const restrict = { on: false };
	const open = (state: EditorState) =>
		editableRanges(state, undefined).map(({ from, to }) => state.doc.textBetween(from, to));
	const begin = () =>
		EditorState.create({
			doc: start(undefined).doc,
			plugins: [
				history(),
				editRestrictionPlugin(
					() => (restrict.on ? protectedBy('readOnly') : undefined),
					() => undefined,
				),
			],
		});
	const run = (state: EditorState, command: typeof undo) => {
		let next = state;
		command(state, (tr) => (next = state.applyTransaction(tr).state));
		return next;
	};
	it.each([
		['the text before it and part of it', 3, 8],
		['part of it and the text after it', 8, 11],
		['all of it with text before it', 2, 11],
	])('opens only what was open after deleting %s', (_name, from, to) => {
		restrict.on = false;
		const state = begin();
		const deleted = state.applyTransaction(state.tr.delete(at(from), at(to))).state;
		const undone = run(deleted, undo);
		expect(textOf(undone)).toBe('hello worldlocked');
		expect(open(undone)).toEqual(['world']);
		expect(undone.doc.firstChild!.attrs.permissions).toEqual([everyone(6, 11)]);
	});
	it('undoes an exception taken off part of the text', () => {
		restrict.on = false;
		const state = begin();
		const off = setEditableRegion(state, false, at(8), at(11));
		if (!('tr' in off)) throw new Error('expected a transaction');
		const narrowed = state.applyTransaction(off.tr).state;
		expect(open(narrowed)).toEqual(['wo']);
		expect(open(run(narrowed, undo))).toEqual(['world']);
	});
	it('keeps an exception that was added just before the protection started', () => {
		restrict.on = false;
		const state = begin();
		const on = setEditableRegion(state, true, at(0), at(3), { group: 'editors' });
		if (!('tr' in on)) throw new Error('expected a transaction');
		const added = state.applyTransaction(on.tr).state;
		restrict.on = true;
		const undone = run(added, undo);
		expect(undone.doc.firstChild!.attrs.permissions).toEqual(
			added.doc.firstChild!.attrs.permissions,
		);
	});
	it('keeps an exception as wide as it was when the protection started', () => {
		restrict.on = false;
		const state = begin();
		const wider = setEditableRegion(state, true, at(3), at(11));
		if (!('tr' in wider)) throw new Error('expected a transaction');
		const widened = state.applyTransaction(wider.tr).state;
		const covered = open(widened);
		expect(covered.join('')).toContain('lo');
		restrict.on = true;
		expect(open(run(widened, undo))).toEqual(covered);
	});
	it('undoes and redoes a split in an exception of a protected document', () => {
		restrict.on = true;
		const state = begin();
		const split = state.applyTransaction(state.tr.split(at(8))).state;
		expect(split.doc.childCount).toBe(3);
		const undone = run(split, undo);
		expect(undone.doc.childCount).toBe(2);
		expect(open(undone)).toEqual(['world']);
		expect(run(undone, redo).doc.childCount).toBe(3);
	});
	it('undoes and redoes typing in an exception of a protected document', () => {
		restrict.on = true;
		const state = begin();
		const typed = state.applyTransaction(state.tr.insertText('big ', at(6))).state;
		const undone = run(typed, undo);
		expect(textOf(undone)).toBe('hello worldlocked');
		expect(open(undone)).toEqual(['world']);
		const redone = run(undone, redo);
		expect(open(redone)).toEqual(['big world']);
	});
});

describe('a paragraph split at or beside its editable range', () => {
	// "LO[ed]CKED": what a rebuilt editor opens must be what this one has open.
	const open = (state: EditorState, ranges: { from: number; to: number }[]) =>
		ranges
			.map(({ from, to }) => state.doc.textBetween(from, to))
			.join('')
			.replace(/\s/g, '');
	it.each([1, 2, 3, 4, 6])('keeps the rest closed when split at %s', (offset) => {
		const doc = schema.node('doc', null, [
			schema.node('paragraph', { permissions: [everyone(2, 4)] }, schema.text('LOedCKED')),
			schema.node('paragraph', null, schema.text('locked')),
		]);
		const plugin = editRestrictionPlugin(
			() => undefined,
			() => 'Ann',
		);
		const state = EditorState.create({ doc, plugins: [plugin] });
		const split = state.applyTransaction(state.tr.split(1 + offset)).state;
		const again = permissionRanges(split.doc);
		expect(open(split, editableRanges(split, 'Ann'))).toBe('ed');
		expect(open(split, again)).toBe('ed');
		const [now] = editableRanges(split, 'Ann');
		for (const range of again) {
			expect(range.from).toBeGreaterThanOrEqual(now!.from);
			expect(range.to).toBeLessThanOrEqual(now!.to);
		}
	});
});
