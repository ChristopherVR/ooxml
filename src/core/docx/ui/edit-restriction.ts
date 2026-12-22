// Enforces Review > Restrict Editing (`w:documentProtection w:edit="readOnly|comments|trackedChanges"`)
// like Word: read only allows edits only inside the editable ranges (`w:permStart`/`w:permEnd` for
// everyone or for who the host says the user is), comments only adds the comments as well, and
// tracked changes forces Track Changes on and keeps it from being turned off. Forms protection has
// its own guard (form-field-guard.ts).
import type { Slice, Node } from 'prosemirror-model';
import {
	Plugin,
	PluginKey,
	TextSelection,
	type EditorState,
	type PluginSpec,
	type Transaction,
} from 'prosemirror-state';
import {
	AddMarkStep,
	AttrStep,
	DocAttrStep,
	RemoveMarkStep,
	ReplaceAroundStep,
	ReplaceStep,
} from 'prosemirror-transform';
import type { EditorView } from 'prosemirror-view';
import { isHistoryTransaction } from 'prosemirror-history';
import type { DocumentProtection, PermissionRange } from '../model';
import { formattingTransactionAllowed } from './formatting-changes';
import type { StyleLocks } from '../style-locks';
import { stripPastedFormatting } from './formatting-restriction';
import { HEADER_FOOTER_INPUT } from './header-footer-history';
import { storyChangeAllowed } from './story-exceptions';
import { separatesDuplicates } from './collaboration-identity';

export type EditRestriction = 'readOnly' | 'comments' | 'trackedChanges';

/** The enforced restriction this guard applies, if any (forms protection is not one of them). */
export function editRestrictionOf(
	protection: DocumentProtection | undefined,
): EditRestriction | undefined {
	if (!protection?.enforced) return undefined;
	const { edit } = protection;
	return edit === 'readOnly' || edit === 'comments' || edit === 'trackedChanges' ? edit : undefined;
}

/** Whether Track Changes is forced on and cannot be turned off. */
export const forcesTrackChanges = (protection: DocumentProtection | undefined): boolean =>
	editRestrictionOf(protection) === 'trackedChanges';

/** Whether headers, footers and notes are closed to editing (anything but tracked changes). */
export function locksStories(protection: DocumentProtection | undefined): boolean {
	return (
		Boolean(protection?.enforced) &&
		(protection?.edit === 'forms' || editRestrictionOf(protection) !== undefined) &&
		protection?.edit !== 'trackedChanges'
	);
}

/** An editable range in editor positions. */
export interface EditableRange {
	id?: string;
	/** The range continues from the previous paragraph, or into the next one. */
	fromPrevious?: true;
	toNext?: true;
	/** Its start marker stands before the paragraph. */
	startsOutside?: true;
	from: number;
	to: number;
	group?: string;
	user?: string;
}

export const editRestrictionKey = new PluginKey<EditableRange[]>('docx-edit-restriction');

const isRemote = (tr: Transaction): boolean => tr.getMeta('y-sync$') !== undefined;

/** The ranges the paragraphs' `permissions` cover, in editor positions. */
export function permissionRanges(doc: Node): EditableRange[] {
	const ranges: EditableRange[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name === 'paragraph') {
			const permissions = node.attrs.permissions as PermissionRange[] | null | undefined;
			const end = pos + node.nodeSize - 1;
			for (const item of permissions ?? [])
				ranges.push({
					id: item.id,
					...(item.fromPrevious && { fromPrevious: true as const }),
					...(item.toNext && { toNext: true as const }),
					...(item.startsOutside && { startsOutside: true as const }),
					from: Math.min(pos + 1 + item.from, end),
					to: Math.min(pos + 1 + item.to, end),
					...(item.group !== undefined && { group: item.group }),
					...(item.user !== undefined && { user: item.user }),
				});
			return false;
		}
		return true;
	});
	return ranges;
}

const inParagraph = (doc: Node, pos: number) =>
	doc.resolve(Math.min(pos, doc.content.size)).parent.type.name === 'paragraph';

/**
 * The ranges after `tr`. One whose whole paragraph was deleted covers nothing until that paragraph
 * is back (moved, or by undo): its `permissions` say what it covers, not what came in its place.
 */
function followRanges(
	ranges: readonly EditableRange[],
	tr: Transaction,
	enforced: boolean,
): EditableRange[] {
	const followed = mapRanges(ranges, tr);
	const room = tr.getMeta('y-sync$') as { isUndoRedoOperation?: boolean } | undefined;
	if (!isHistoryTransaction(tr) && !room?.isUndoRedoOperation) return followed;
	// Undo puts text back at an edge of a range, or where all of it was, and the mapping alone takes
	// that text in. The paragraphs say what the range covered then, but not what somebody else typed
	// since: only what both cover is open.
	const held = permissionRanges(tr.doc);
	const gone = ({ id, from }: EditableRange) =>
		!inParagraph(tr.doc, from) && !held.some((range) => range.id === id);
	// Undoing one's own edits, exceptions changed in the pane included, while nothing is locked.
	if (!enforced && !room) return [...held, ...followed.filter(gone)];
	const undone = held.flatMap((range) => {
		const same = followed.filter(({ id }) => id === range.id);
		const near = same.filter((other) => touches(other, range.from, range.to));
		if (!near.length) {
			const { parent } = tr.doc.resolve(range.from);
			return same.some(({ from }) => tr.doc.resolve(from).parent === parent) ? [] : [range];
		}
		const from = Math.max(range.from, Math.min(...near.map((other) => other.from)));
		const to = Math.min(range.to, Math.max(...near.map((other) => other.to)));
		return from <= to ? [{ ...range, from, to }] : [];
	});
	return [...undone, ...followed.filter(gone)];
}

/** The ranges after `tr` as its steps move them. */
function mapRanges(ranges: readonly EditableRange[], tr: Transaction): EditableRange[] {
	const kept: EditableRange[] = [];
	const gone: EditableRange[] = [];
	for (const range of ranges) {
		const from = tr.mapping.map(range.from, -1);
		const to = tr.mapping.map(range.to, 1);
		if (inParagraph(tr.before, range.from) && inParagraph(tr.doc, from))
			kept.push({ ...range, from, to });
		else gone.push({ ...range, from, to: from });
	}
	if (!gone.length) return kept;
	const found = permissionRanges(tr.doc).filter(
		(range) =>
			gone.some(({ id }) => id === range.id) &&
			!kept.some(({ id, from, to }) => id === range.id && from <= range.to && to >= range.from),
	);
	const waiting = gone.filter(
		(range, index) =>
			!inParagraph(tr.doc, range.from) &&
			!found.some(({ id }) => id === range.id) &&
			gone.findIndex(({ id }) => id === range.id) === index,
	);
	return [...kept, ...found, ...waiting];
}

/** What each paragraph holds of `ranges`, by its position: a split leaves one range over two. */
function rangesByParagraph(
	doc: Node,
	ranges: readonly EditableRange[],
): Map<number, PermissionRange[]> {
	const byParagraph = new Map<number, PermissionRange[]>();
	for (const range of ranges) {
		// One whose paragraph was deleted has no place now.
		if (!inParagraph(doc, range.from)) continue;
		const to = Math.min(range.to, doc.content.size);
		doc.nodesBetween(Math.min(range.from, to), to, (node, pos) => {
			if (node.type.name !== 'paragraph') return true;
			const base = pos + 1;
			const end = pos + node.nodeSize - 1;
			if (range.from > end || to < base) return false;
			byParagraph.set(pos, [
				...(byParagraph.get(pos) ?? []),
				{
					id: range.id ?? '0',
					...(range.group !== undefined && { group: range.group }),
					...(range.user !== undefined && { user: range.user }),
					from: Math.max(range.from, base) - base,
					to: Math.min(to, end) - base,
					...((range.fromPrevious || range.from < base) && { fromPrevious: true as const }),
					...((range.toNext || to > end) && { toNext: true as const }),
					...(range.startsOutside && range.from >= base && { startsOutside: true as const }),
				},
			]);
			return false;
		});
	}
	return byParagraph;
}

/** Who the host says is editing: the `w:ed` names and the `w:edGrp` groups that are theirs. */
export interface EditingUser {
	names?: readonly string[] | undefined;
	groups?: readonly string[] | undefined;
}

/**
 * Whether `user` may edit the range: Word's "Everyone" exception, one for a group they are in or
 * one for them by name. Of a range that names both a group and a person, both must hold.
 */
export function rangeAllows(
	{ group, user: name }: Pick<PermissionRange, 'group' | 'user'>,
	user: EditingUser | string | undefined,
): boolean {
	const { names = [], groups = [] } = typeof user === 'string' ? { names: [user] } : (user ?? {});
	const isIn = (list: readonly string[], value: string) =>
		list.some((item) => item.toLowerCase() === value.toLowerCase());
	if (group === undefined && name === undefined) return false;
	return (
		(group === undefined || group === 'everyone' || (group !== 'none' && isIn(groups, group))) &&
		(name === undefined || isIn(names, name))
	);
}

/** The ranges `user` may edit in `state`, mapped through every edit made since the document opened. */
export const editableRanges = (
	state: EditorState,
	user: EditingUser | string | undefined,
): EditableRange[] =>
	(editRestrictionKey.getState(state) ?? []).filter((range) => rangeAllows(range, user));

/**
 * Whether undo or redo leaves the exceptions to the protection: each of `all` is still on a paragraph
 * after `tr`, unless its paragraph went, and `tr` does more than change which text they cover.
 */
function keepsRanges(tr: Transaction, all: readonly EditableRange[]): boolean {
	if (tr.steps.every((step) => step instanceof AttrStep && step.attr === 'permissions'))
		return false;
	const terms = ({ id, group, user }: EditableRange) =>
		JSON.stringify([id, group?.toLowerCase(), user?.toLowerCase()]);
	const after = new Set(permissionRanges(tr.doc).map(terms));
	return all.every(
		(range) =>
			!inParagraph(tr.before, range.from) ||
			!inParagraph(tr.doc, tr.mapping.map(range.from, -1)) ||
			after.has(terms(range)),
	);
}

/**
 * Whether the transaction only changes the document the way the restriction allows, for a user who
 * may edit `ranges` of `all` the document has, and those of its headers and notes `allows` names.
 */
export function transactionAllowed(
	tr: Transaction,
	restriction: EditRestriction,
	ranges: readonly EditableRange[],
	all: readonly EditableRange[] = ranges,
	allows: (range: PermissionRange) => boolean = () => false,
): boolean {
	// Undoing what was done before the protection started must not take an exception away.
	if (
		restriction !== 'trackedChanges' &&
		tr.docChanged &&
		isHistoryTransaction(tr) &&
		!keepsRanges(tr, all)
	)
		return false;
	return tr.steps.every((step, index) => {
		if (step instanceof DocAttrStep) {
			const { attr, value } = step as unknown as { attr: string; value: unknown };
			if (restriction === 'trackedChanges') return !(attr === 'trackChanges' && !value);
			if (attr === 'sectionParts' || attr === 'noteParts') {
				// From the header or note's own editor, which has this guard too, or its undo.
				if (!tr.getMeta(HEADER_FOOTER_INPUT) && !isHistoryTransaction(tr)) return false;
				const now = (tr.docs[index + 1] ?? tr.doc).attrs[attr];
				return storyChangeAllowed(attr, tr.docs[index]!.attrs[attr], now, allows);
			}
			return restriction === 'comments' && attr === 'commentThreads';
		}
		// Block ids are bookkeeping the editor assigns.
		if (step instanceof AttrStep && (step as unknown as { attr: string }).attr === 'id')
			return true;
		if (restriction === 'trackedChanges') return true;
		if (
			restriction === 'comments' &&
			(step instanceof AddMarkStep || step instanceof RemoveMarkStep) &&
			(step as unknown as { mark: { type: { name: string } } }).mark.type.name === 'comment'
		)
			return true;
		const map = tr.mapping.slice(0, index);
		const within = (from: number, to: number) =>
			ranges.some((range) => from >= map.map(range.from, -1) && to <= map.map(range.to, 1));
		// Undo restores where the ranges were (`followRanges`), but none that is gone since.
		if (step instanceof AttrStep && step.attr === 'permissions' && isHistoryTransaction(tr))
			return ((step.value as PermissionRange[] | null) ?? []).every(({ id, group, user }) =>
				all.some((range) => range.id === id && range.group === group && range.user === user),
			);
		if (step instanceof AttrStep) {
			const { pos } = step as unknown as { pos: number };
			return within(pos, pos + 1);
		}
		if (
			step instanceof ReplaceStep ||
			step instanceof ReplaceAroundStep ||
			step instanceof AddMarkStep ||
			step instanceof RemoveMarkStep
		) {
			const { from, to } = step as unknown as { from: number; to: number };
			return within(from, to);
		}
		return false;
	});
}

/** What {@link formattingLimited} and {@link refusesFormatting} read from the plugin. */
interface RestrictionSpec {
	/** The id of every range the document had or was given: a new one never takes an old one's. */
	ids: Set<number>;
	limitsFormatting(): boolean;
	strip(slice: Slice, state: EditorState, plain?: boolean): Slice;
	refused?: ((view: EditorView) => void) | undefined;
}
const specOf = (state: EditorState) =>
	editRestrictionKey.get(state)?.spec as RestrictionSpec | undefined;

/** Whether the editor enforces "Limit formatting to a selection of styles". */
export const formattingLimited = (state: EditorState): boolean =>
	Boolean(specOf(state)?.limitsFormatting());

/** `slice` as formatting protection lets it in: without its direct formatting, as a paste. */
export const limitedSlice = (state: EditorState, slice: Slice): Slice =>
	specOf(state)?.strip(slice, state) ?? slice;

/** For a formatting command the guard does not see: whether to stop, after telling the user. */
export function refusesFormatting(view: EditorView): boolean {
	if (!formattingLimited(view.state)) return false;
	specOf(view.state)?.refused?.(view);
	return true;
}

/**
 * Rejects local edits the enforced restriction forbids. `user` says whose exceptions count besides
 * those for everyone: who the host says is editing, not a name they gave. The editable ranges
 * follow the text through edits. With `styles`, which says what styles are locked, formatting
 * protection is enforced too, and `refused` is called when an edit the user made was refused for
 * its formatting.
 */
export function editRestrictionPlugin(
	protection: () => DocumentProtection | undefined,
	user: () => EditingUser | string | undefined,
	styles?: () => StyleLocks,
	refused?: (view: EditorView) => void,
): Plugin<EditableRange[]> {
	const limitsFormatting = () => {
		const current = styles && protection();
		return Boolean(current?.enforced && current.formatting);
	};
	const strip = (slice: Slice, state: EditorState, plain?: boolean) =>
		styles && limitsFormatting()
			? stripPastedFormatting(slice, styles().locked, state, plain)
			: slice;
	let refusal = false;
	const spec: PluginSpec<EditableRange[]> & RestrictionSpec = {
		key: editRestrictionKey,
		ids: new Set(),
		limitsFormatting,
		strip,
		refused,
		props: {
			// Text dragged within this editor only moves: it keeps its formatting.
			transformPasted: (slice, view, plain) =>
				view.dragging?.move ? slice : strip(slice, view.state, plain),
		},
		view: () => ({
			// A refused transaction leaves the state as it was; a state a command only tried does not
			// reach the view.
			update(view, previous) {
				if (refusal && view.state === previous) refused?.(view);
				refusal = false;
			},
		}),
		state: {
			init: (_config, state) => {
				const ranges = permissionRanges(state.doc);
				for (const { id } of ranges) spec.ids.add(Number(id));
				return ranges;
			},
			apply: (tr, ranges) =>
				tr.getMeta(editRestrictionKey) === 'reset'
					? permissionRanges(tr.doc)
					: tr.docChanged
						? followRanges(ranges, tr, editRestrictionOf(protection()) !== undefined)
						: ranges,
		},
		// The paragraphs' `permissions` follow the text through edits, so saving and rebuilding the
		// editor from the model see the ranges where they are now.
		appendTransaction: (transactions, _old, state) => {
			if (!transactions.some((tr) => tr.docChanged && !isRemote(tr))) return null;
			const ranges = editRestrictionKey.getState(state) ?? [];
			if (!ranges.length) return null;
			const tr = state.tr;
			const byParagraph = rangesByParagraph(state.doc, ranges);
			// A range whose paragraph was deleted has no place in a paragraph now.
			const known = new Set(
				ranges.flatMap(({ id, from }) => (inParagraph(state.doc, from) ? [id ?? '0'] : [])),
			);
			// A paragraph copied from another by a split or a paste has that one's ranges too: the
			// ones that do not reach it are not its own.
			state.doc.descendants((node, pos) => {
				if (node.type.name !== 'paragraph') return true;
				const own = node.attrs.permissions as PermissionRange[] | null | undefined;
				if (own?.some(({ id }) => known.has(id)) && !byParagraph.has(pos))
					byParagraph.set(
						pos,
						own.filter(({ id }) => !known.has(id)),
					);
				return false;
			});
			for (const [pos, list] of byParagraph) {
				const node = state.doc.nodeAt(pos);
				if (node && JSON.stringify(node.attrs.permissions) !== JSON.stringify(list))
					tr.setNodeAttribute(pos, 'permissions', list.length ? list : null);
			}
			// In the history with the edit, so that undoing it says where the ranges were.
			return tr.docChanged ? tr : null;
		},
		filterTransaction: (tr, state) => {
			// Everybody in a room gives copies of a block the same ids: no edit, and no formatting.
			if (separatesDuplicates(tr, state)) return true;
			const restriction = editRestrictionOf(protection());
			if (
				restriction &&
				tr.docChanged &&
				!isRemote(tr) &&
				!transactionAllowed(
					tr,
					restriction,
					editableRanges(state, user()),
					editRestrictionKey.getState(state) ?? [],
					(range) => rangeAllows(range, user()),
				)
			)
				return false;
			// Formatting protection is its own restriction: it also holds in an editable range.
			if (!styles || !limitsFormatting() || formattingTransactionAllowed(tr, state, styles()))
				return true;
			refusal = true;
			return false;
		},
	};
	return new Plugin<EditableRange[]>(spec);
}

/** Why Restrict Editing's exceptions could not change the selection. */
export type ExceptionResult = { tr: Transaction } | { error: 'empty' };

const touches = (range: { from: number; to: number }, from: number, to: number) =>
	range.from <= to && range.to >= from;

/** Whom an exception is for. */
export type ExceptionFor = Pick<PermissionRange, 'group' | 'user'>;
const EVERYONE: ExceptionFor = { group: 'everyone' };
/** Whether two exceptions are for the same people: letter case does not matter ({@link rangeAllows}). */
const sameTerms = (a: ExceptionFor, b: ExceptionFor) =>
	a.group?.toLowerCase() === b.group?.toLowerCase() &&
	a.user?.toLowerCase() === b.user?.toLowerCase();

/**
 * Marks the selection as an editable region for `who`, everyone by default (Restrict Editing >
 * Exceptions), or takes the mark off it. The ranges are kept per paragraph: one that runs through
 * several, or over the columns of a table, becomes one range for each paragraph it covers.
 */
export function setEditableRegion(
	state: EditorState,
	on: boolean,
	from: number = state.selection.from,
	to: number = state.selection.to,
	who: ExceptionFor = EVERYONE,
): ExceptionResult {
	return setEditableRegions(state, on, [{ from, to }], who);
}

/** {@link setEditableRegion} for several ranges, such as the cells of a column, as one change. */
export function setEditableRegions(
	state: EditorState,
	on: boolean,
	ranges: readonly { from: number; to: number }[],
	who: ExceptionFor = EVERYONE,
): ExceptionResult {
	if (ranges.every(({ from, to }) => from === to)) return { error: 'empty' };
	const ordered = [...ranges].sort((a, b) => a.from - b.from);
	const all = editRestrictionKey.getState(state) ?? permissionRanges(state.doc);
	const used = specOf(state)?.ids ?? new Set<number>();
	for (const { id } of all) used.add(Number(id));
	let last = 0;
	const newId = () => {
		while (used.has(++last));
		used.add(last);
		return String(last);
	};
	const byParagraph = rangesByParagraph(state.doc, all);
	// The ranges that go on outside a paragraph where the selection changes them.
	const divided = new Set<string>();
	for (const { from, to } of ordered)
		state.doc.nodesBetween(from, to, (node, pos) => {
			if (node.type.name !== 'paragraph') return true;
			const [start, end] = [Math.max(from - pos - 1, 0), Math.min(to - pos - 1, node.content.size)];
			for (const range of byParagraph.get(pos) ?? [])
				if (
					(range.fromPrevious || range.toNext || range.startsOutside) &&
					sameTerms(range, who) &&
					touches(range, start, end)
				)
					divided.add(range.id);
			return false;
		});
	const tr = state.tr;
	let next = 0;
	state.doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph') return true;
		const base = pos + 1;
		const end = pos + node.nodeSize - 1;
		while (next < ordered.length && ordered[next]!.to <= pos) next++;
		const selected: { from: number; to: number }[] = [];
		for (let at = next; at < ordered.length && ordered[at]!.from < pos + node.nodeSize; at++)
			selected.push(ordered[at]!);
		const own = byParagraph.get(pos) ?? [];
		if (!selected.length && !own.some(({ id }) => divided.has(id))) return false;
		const pieces = own.map((range): PermissionRange => {
			if (!divided.has(range.id)) return range;
			const { fromPrevious: _from, toNext: _to, startsOutside: _starts, ...terms } = range;
			return { ...terms, id: newId() };
		});
		let kept = pieces;
		for (const { from, to } of selected) {
			const a = Math.max(from, base) - base;
			const b = Math.min(to, end) - base;
			if (b <= a && (node.content.size > 0 || !on)) continue;
			const mine = kept.filter((range) => sameTerms(range, who));
			const others = kept.filter((range) => !sameTerms(range, who));
			if (on) {
				const merged = mine.filter((range) => touches(range, a, b));
				kept = [
					...others,
					...mine.filter((range) => !merged.includes(range)),
					{
						id: merged[0]?.id ?? newId(),
						...who,
						from: Math.min(a, ...merged.map((range) => range.from)),
						to: Math.max(b, ...merged.map((range) => range.to)),
					},
				];
			} else {
				kept = others;
				for (const range of mine) {
					if (range.to <= a || range.from >= b) kept.push(range);
					else {
						if (range.from < a) kept.push({ ...range, to: a });
						if (range.to > b)
							kept.push({ ...range, id: range.from < a ? newId() : range.id, from: b });
					}
				}
			}
		}
		kept = [...kept].sort((x, y) => x.from - y.from);
		if (JSON.stringify(kept) !== JSON.stringify(node.attrs.permissions ?? []))
			tr.setNodeAttribute(pos, 'permissions', kept.length ? kept : null);
		return false;
	});
	return { tr: tr.setMeta(editRestrictionKey, 'reset') };
}

/**
 * The next region `user` may edit after the selection (Word's "Find next region I can edit"),
 * wrapping to the first one, as a selection of its text; null when there is none.
 */
export function nextEditableRegion(
	state: EditorState,
	user: EditingUser | string | undefined,
): TextSelection | null {
	const ranges = editableRanges(state, user)
		.filter((range) => range.to >= range.from)
		.sort((a, b) => a.from - b.from);
	const next = ranges.find((range) => range.from > state.selection.from) ?? ranges[0];
	return next ? TextSelection.create(state.doc, next.from, next.to) : null;
}
