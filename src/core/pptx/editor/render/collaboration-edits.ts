/**
 * collaboration-edits.ts: what each edit did to the values a room holds whole.
 *
 * A table, a chart, the shapes of a group, a slide's notes and its comments are one JSON text each,
 * so of two people who change one at the same moment Yjs keeps the last writer's text. Every change
 * to one is therefore also noted in a map of its own, `pptx:edits`: from which state it started and
 * what it replaced. A reader that finds a change the kept text does not include merges it in
 * (collaboration-rebase.ts), and the next writer writes the merged value and notes that both are in
 * it. All of it follows from what the document holds, so everyone reads the same.
 *
 * An editor that does not know the map writes whole texts and leaves it alone. It cannot damage
 * anything by that: the text then no longer is the one its note (`<key>~`) names, so it stands as it
 * is and the changes from before it count as settled. The notes are a peer's data like all others:
 * one that does not fit the text it claims to continue is not used, and how many are read and how
 * much text is looked at is limited.
 */
import { newMediaId } from './collaboration-media-token';
import { rebaseField } from './collaboration-rebase';
import type { YArrayLike, YDeepObserver, YDocLike, YMapLike } from './collaboration-sync';
import { commonPrefixLength, commonSuffixLength } from './collaboration-text-merge';

export const YDOC_EDITS_KEY = 'pptx:edits';
/**
 * One entry for each editing session, renamed by every write that notes an edit. An undo manager
 * tracks this map and not the notes, which others build on. Without it, undoing an edit whose text
 * somebody else replaced since would change nothing that Yjs knows of, and Yjs then takes back the
 * edit before it as well.
 */
export const YDOC_EDIT_STEPS_KEY = 'pptx:edit-steps';

/** The keys whose changes are noted, with the field each holds. */
const FIELDS: Readonly<Record<string, string>> = {
	_td: 'tableData',
	_cd: 'chartData',
	_ch: 'children',
	_ns: 'notesSegments',
	_cm: 'comments',
};

/** Fields that an item of their type always has. */
const NEVER_EMPTY: ReadonlySet<string> = new Set(['tableData', 'chartData', 'children']);

/** Notes kept for one value; an edit older than all of them is no longer merged. */
const MAX_NOTES = 64;
const MAX_NOTES_LENGTH = 500_000;
const MAX_TEXT_LENGTH = 8_000_000;
const MAX_MERGES = 16;
/** Notes read for one value, the newest: what a few people wrote while none saw the others. */
const MAX_READ = 128;
/** Values of deleted items that keep their notes. */
const MAX_GONE = 64;
/** Characters looked at to merge one value. */
const MAX_WORK = 96_000_000;
/** Comparisons after which no other merge of one value begins. */
const MAX_COMPARED = 16_000_000;
const MAX_ORDER = 1_000_000_000;

/** Where a text differs from the one before: the place, what was there, what is there now. */
type Patch = readonly [at: number, removed: string, added: string];

interface Note {
	/** The value: slide id, element id ('' for the slide itself) and key. */
	k: string;
	/** Higher than every note it was written after. */
	n: number;
	/** The states it continues, the one the room held as its text first. */
	p: readonly string[];
	/** From that text to all of these states merged, when there is more than one. */
	m?: Patch;
	/** What the edit did. */
	d: Patch;
	/** The hash of the text it left. */
	h: string;
}
type Notes = Map<string, Note>;

interface State {
	/** The value with every change in it. */
	text: string;
	/** The states `text` includes, for the next note. */
	parents: string[];
	/** Changes there was no place for. */
	dropped: string[];
}

export const isLoggedKey = (key: string): boolean => Object.hasOwn(FIELDS, key);
const noteKey = (key: string): string => `${key}~`;
/** Whether `key` names the note of a value; no field of the deck. */
export const isEditNoteKey = (key: string): boolean =>
	key.endsWith('~') && isLoggedKey(key.slice(0, -1));

/** Two different 32-bit sums and the length. It finds a text again; it protects nothing. */
function hashOf(text: string): string {
	let [a, b] = [0x811c9dc5, 0x1000193];
	for (let index = 0; index < text.length; index++) {
		const code = text.charCodeAt(index);
		a = Math.imul(a ^ code, 0x1000193);
		b = Math.imul(b ^ code, 0x9e3779b1) ^ (b >>> 15);
	}
	return [a, b, text.length].join('.');
}

function patchOf(from: string, to: string): Patch {
	const start = commonPrefixLength(from, to);
	const end = commonSuffixLength(from, to, start);
	return [start, from.slice(start, from.length - end), to.slice(start, to.length - end)];
}

const isPatch = (value: unknown): value is Patch =>
	Array.isArray(value) &&
	Number.isSafeInteger(value[0]) &&
	value[0] >= 0 &&
	typeof value[1] === 'string' &&
	typeof value[2] === 'string';

function isNote(value: unknown): value is Note {
	const { k, n, p, m, d, h } = (value ?? {}) as Partial<Note>;
	return (
		typeof k === 'string' &&
		Number.isSafeInteger(n) &&
		n! > 0 &&
		n! <= MAX_ORDER &&
		Array.isArray(p) &&
		p.length > 0 &&
		p.length <= MAX_NOTES &&
		[h, ...p].every((id) => typeof id === 'string') &&
		isPatch(d) &&
		(m === undefined || isPatch(m))
	);
}

/** `ids` and every state they came from. */
function ancestorsOf(notes: Notes, ids: string[]): Set<string> {
	const known = new Set<string>();
	const open = [...ids];
	for (let id = open.pop(); id !== undefined; id = open.pop()) {
		if (!known.has(id)) {
			known.add(id);
			open.push(...(notes.get(id)?.p ?? []));
		}
	}
	return known;
}

const parse = (text: string): unknown => (text === '' ? undefined : JSON.parse(text));

/** The newest first; which one counts as newer is the same for everyone. */
const newestFirst = (notes: Iterable<[string, Note]>): [string, Note][] =>
	[...notes].sort(([a, x], [b, y]) => y.n - x.n || (a < b ? 1 : -1));

/** The texts of the states around the one the room holds, each worked out from a neighbour. */
interface Texts {
	/** The text of a state, or undefined when no notes lead to it, or too many. */
	of: (id: string) => string | undefined;
	/** The text the edit of a note was made to: its parents, merged. */
	before: (id: string) => string | undefined;
}

function textsAround(notes: Notes, current: string, raw: string): Texts {
	let left = MAX_WORK;
	const spend = (length: number): boolean => (left -= length) >= 0;
	const patched = (text: string | undefined, patch: Patch | undefined): string | undefined => {
		if (text === undefined || !patch) {
			return text;
		}
		const [at, removed, added] = patch;
		const length = text.length - removed.length + added.length;
		return length <= MAX_TEXT_LENGTH &&
			spend(text.length + added.length) &&
			text.startsWith(removed, at)
			? text.slice(0, at) + added + text.slice(at + removed.length)
			: undefined;
	};
	const unpatched = (text: string | undefined, patch: Patch | undefined): string | undefined =>
		patched(text, patch && [patch[0], patch[2], patch[1]]);

	const texts = new Map([[current, raw]]);
	/** The oldest state reached going back from the current one. */
	let oldest: string | undefined = current;
	const goBack = (): void => {
		const id = oldest!;
		const note = notes.get(id);
		oldest = undefined;
		const text = note && unpatched(unpatched(texts.get(id), note.d), note.m);
		if (text !== undefined && !texts.has(note!.p[0]!)) {
			oldest = note!.p[0]!;
			texts.set(oldest, text);
		}
	};
	const of = (id: string): string | undefined => {
		// From the state back to one with a known text, and then forward again.
		const way = new Set<string>();
		let at = id;
		for (; !texts.has(at) && !way.has(at) && notes.has(at); at = notes.get(at)!.p[0]!) {
			way.add(at);
		}
		way.add(at);
		while (!texts.has(at) && oldest !== undefined && !way.has(oldest)) {
			goBack();
		}
		const steps = [...way];
		let step = steps.findIndex((state) => texts.has(state));
		if (step < 0) {
			return undefined;
		}
		for (; step > 0; step--) {
			const note = notes.get(steps[step - 1]!)!;
			const text = patched(patched(texts.get(steps[step]!), note.m), note.d);
			if (text === undefined) {
				return undefined;
			}
			texts.set(steps[step - 1]!, text);
		}
		return texts.get(id);
	};
	return { of, before: (id) => unpatched(of(id), notes.get(id)?.d) };
}

/** The rows and columns of a table or a chart. */
function sizeOf(value: unknown): readonly [rows: number, columns: number] {
	const { rows, series } = (value ?? {}) as { rows?: unknown; series?: unknown };
	const lines = (Array.isArray(rows) ? rows : Array.isArray(series) ? series : []) as {
		cells?: unknown[];
		values?: unknown[];
	}[];
	const columns = lines.map((line) => (line?.cells ?? line?.values)?.length ?? 0);
	return [lines.length, columns.reduce((most, count) => Math.max(most, count), 0)];
}

/** About how many comparisons a merge makes at most, told by sizes alone: the same for everyone. */
function comparisonsOf(field: string, base: string, others: readonly string[]): number {
	const length = others.reduce((sum, text) => sum + text.length, base.length);
	if (field === 'notesSegments') {
		return Math.min(20_000_000, 200 * length);
	}
	if (field !== 'tableData' && field !== 'chartData') {
		return 4 * length;
	}
	const [rows, columns] = sizeOf(parse(base));
	// The most one search makes; its equal ends are compared even where it then gives up.
	const matches = (count: number): number => Math.min(count, 4_000_000);
	return others.reduce((sum, text) => {
		const [nextRows, nextColumns] = sizeOf(parse(text));
		// Each version is matched twice.
		return (
			sum +
			2 * matches(rows * nextRows * (columns + 1)) +
			2 * matches(columns * nextColumns * (Math.min(rows, nextRows) + 1))
		);
	}, length);
}

/**
 * The change from `base` to `own`, made to `text`; undefined when there is no place for it. Where
 * both changed the same thing, `text` has the later one, which stays. `undo`: see `rebaseField`.
 * `onLost`: a word of the change is left out, since `text` has another one in its place.
 */
function carryOver(
	field: string,
	base: string,
	text: string,
	own: string,
	undo?: 'matched' | 'byPlace',
	onLost?: () => void,
): string | undefined {
	try {
		const values = [base, text, own].map(parse);
		if (text === base) {
			return own;
		}
		// No comments are an empty list next to some.
		const isList = values.some(Array.isArray);
		const [from, now, value] = values.map((item) => item ?? (isList ? [] : undefined));
		const merged = rebaseField(field, from, now, value, undo);
		if (merged?.isLost) {
			onLost?.();
		}
		return merged && (JSON.stringify(merged.value) ?? '');
	} catch {
		return undefined;
	}
}

/** Edits to leave out: an undo took them back, which the notes do not say yet. */
type Skipped = ReadonlySet<string> | undefined;

/** The open changes in runs that one person made one after the other, oldest first. */
function runsOf(open: readonly [string, Note][], skipped: Skipped): string[][] {
	const next = new Map<string, string>();
	const joined = new Set<string>();
	for (const [id, { p }] of open) {
		if (p.length === 1 && !next.has(p[0]!) && !skipped?.has(id) && !skipped?.has(p[0]!)) {
			next.set(p[0]!, id);
		}
	}
	const ids = new Set(open.map(([id]) => id));
	next.forEach((id, parent) => ids.has(parent) && joined.add(id));
	const notes = new Map(open);
	let waiting = [...ids].filter((id) => !joined.has(id));
	const runs: string[][] = [];
	const done = new Set<string>();
	for (let ready = waiting; ready.length > 0;) {
		ready = waiting.filter((id) =>
			notes.get(id)!.p.every((parent) => !ids.has(parent) || done.has(parent)),
		);
		for (const id of ready) {
			const run = [id];
			for (let item = next.get(id); item !== undefined; item = next.get(item)) {
				run.push(item);
			}
			run.forEach((item) => done.add(item));
			runs.push(run);
		}
		waiting = waiting.filter((id) => !done.has(id));
	}
	return runs;
}

/**
 * Put the changes that the text a room kept does not include into it. Each is taken as the
 * difference between the state it was made to and the one it left, both as their notes tell them, so
 * nothing that the kept text also has counts twice, whatever way it got there.
 */
function mergeOpen(
	field: string,
	notes: Notes,
	open: readonly [string, Note][],
	current: string,
	raw: string,
	skipped: Skipped,
): { text: string; dropped: string[] } {
	const texts = textsAround(notes, current, raw);
	let text = raw;
	let merges = 0;
	let compared = 0;
	const dropped: string[] = [];
	for (const run of runsOf(open, skipped)) {
		// Notes that only say what was merged change nothing.
		if (skipped?.has(run[0]!) || run.every((id) => notes.get(id)!.d[1] === notes.get(id)!.d[2])) {
			continue;
		}
		const last = run.at(-1)!;
		const own = texts.of(last);
		const base = texts.before(run[0]!);
		if (own !== undefined && (own === base || own === text)) {
			continue;
		}
		let merged: string | undefined;
		let isLost = false;
		if (own !== undefined && base !== undefined) {
			const isFree = text === base;
			if (isFree || (merges < MAX_MERGES && compared < MAX_COMPARED)) {
				merged = carryOver(field, base, text, own, undefined, () => (isLost = true));
			}
			// Counted afterwards, so that one merge is always made, however large.
			if (merged !== undefined && !isFree) {
				merges++;
				compared += comparisonsOf(field, base, [text, own]);
			}
		}
		if (merged === undefined) {
			dropped.push(last);
		} else {
			if (isLost) {
				dropped.push(last);
			}
			text = merged;
		}
	}
	return { text, dropped };
}

function stateOf(
	field: string,
	notes: Notes,
	raw: string | undefined,
	named: string | undefined,
	skipped: Skipped,
): State {
	const text = raw ?? '';
	const hash = hashOf(text);
	const newest = newestFirst(notes);
	const isNamed = named !== undefined && notes.get(named)?.h === hash;
	// Notes there before the text was marked: it was moved, or is still the one they start from.
	const matching =
		named === undefined ? newest.find(([, note]) => note.h === hash)?.[0] : undefined;
	const start = `~${hash}`;
	const current = isNamed ? named : (matching ?? start);
	// Written by an editor that keeps no notes: it stands as it is.
	const isForeign =
		!isNamed &&
		matching === undefined &&
		(named !== undefined || !newest.some(([, { p }]) => p.includes(start)));
	const known = ancestorsOf(notes, isForeign && named !== undefined ? [current, named] : [current]);
	const open = newest.reverse().filter(([id]) => !known.has(id));
	const continued = new Set(open.flatMap(([, note]) => note.p));
	const heads = open.map(([id]) => id).filter((id) => !continued.has(id));
	const parents = [current, ...(isForeign && named !== undefined ? [named] : []), ...heads].slice(
		0,
		MAX_NOTES,
	);
	return heads.length === 0 || isForeign
		? { text, parents, dropped: [] }
		: { ...mergeOpen(field, notes, open, current, text, skipped), parents };
}

/**
 * The notes this page wrote, oldest first, with the value each is about: to say so when one of its
 * changes finds no place, and for its undo.
 */
interface OwnEdits {
	/** The entry in `pptx:edit-steps` of each editor on this page, by the origin of its writes. */
	sessions: Map<unknown, string>;
	notes: Map<string, string>;
	/** Edits that also put somebody else's change into the text, which stays when a note goes. */
	merging: Set<string>;
	/** By value, the last note of an undo that found no place, until the next edit. */
	stuck: Map<string, string>;
	/** Edits whose last undo or redo found no place: the next one has nothing to take back. */
	idle: Set<string>;
}
const ownEdits = new WeakMap<object, OwnEdits>();

function ownEditsOf(ydoc: object): OwnEdits {
	const own = ownEdits.get(ydoc) ?? {
		sessions: new Map(),
		notes: new Map(),
		merging: new Set(),
		stuck: new Map(),
		idle: new Set(),
	};
	ownEdits.set(ydoc, own);
	return own;
}

/** The edits this page noted, oldest first: the note of each and the value it is about. */
export const notedEdits = (ydoc: YDocLike): ReadonlyMap<string, string> => ownEditsOf(ydoc).notes;

/** Noted edits that one undo took back, or one redo made again, in the order they were made. */
export interface EditStep {
	edits: readonly (readonly [note: string, value: string])[];
	isRedo: boolean;
}

type Kept = Pick<YMapLike, 'get'>;

/** The slide and element a value belongs to; no element for the slide's own. */
export type EditPlace = readonly [slideId: string | undefined, elementId?: string];

export interface RoomEdits {
	/** The text of a value with everyone's changes, also while it is not in `ymap`; `lost` gets those of this page with no place. */
	read: (ymap: YMapLike, place: EditPlace, key: string, lost: string[]) => string | undefined;
	/** Change a value, or write it on a new map (`isNew`) of an item that may have moved. */
	write: (
		ymap: YMapLike,
		place: EditPlace,
		key: string,
		next: string | undefined,
		isNew?: boolean,
	) => void;
	/** The whole deck is written anew: nothing before it is to be merged. */
	clear: () => void;
	/**
	 * After the last write of a change by the editor that writes with `origin`: name it for the undo
	 * history, and forget what was noted for items that `slides` lost, but for the last ones: Undo
	 * may follow.
	 */
	finish: (slides: YArrayLike, origin: unknown) => void;
	/**
	 * Note what an undo or redo, run after these notes were read, did to the values: to everyone it
	 * is one more change. The notes tell what the edits were; the text Yjs put back is from before
	 * everything that was merged into it since. `except`: slides that were written anew since, as
	 * they should be.
	 */
	undone: (slides: YArrayLike, step: EditStep, except?: ReadonlySet<string>) => void;
}

/** The maps of the slides and their elements, with the place of each. */
function forEachItem(
	slides: YArrayLike | undefined,
	visit: (ymap: YMapLike, place: EditPlace) => void,
): void {
	for (const slide of (slides?.toArray() ?? []) as YMapLike[]) {
		const slideId = slide.get('id') as string | undefined;
		visit(slide, [slideId]);
		for (const element of ((slide.get('elements') as YArrayLike | undefined)?.toArray() ??
			[]) as YMapLike[]) {
			visit(element, [slideId, element.get('id') as string]);
		}
	}
}

/** The last state worked out of each value: reading the deck again must not merge it again. */
interface LastState {
	raw: string | undefined;
	named: string | undefined;
	notes: readonly Note[];
	state: State;
}
const lastStates = new WeakMap<object, Map<string, LastState>>();

/**
 * What a map last held of the fields in NEVER_EMPTY, with its note. Updates may arrive out of
 * order, and of one that has to wait for another Yjs applies the deletions at once: until the rest
 * comes the map then has no table at all. This page goes on with the one before, so that an edit
 * made meanwhile starts from a state the others know.
 */
const lastHeld = new WeakMap<YMapLike, Map<string, Map<string, unknown>>>();
function hold(ymap: YMapLike, key: string, text: string, named: unknown): void {
	if (NEVER_EMPTY.has(FIELDS[key]!)) {
		const held = lastHeld.get(ymap) ?? new Map<string, Map<string, unknown>>();
		const pair: [string, unknown][] = [
			[key, text],
			[noteKey(key), named],
		];
		lastHeld.set(ymap, held.set(key, new Map(pair)));
	}
}
/** Whether a change is waiting for an earlier one. Without it, what is not there was taken out. */
function isWaiting(ydoc: YDocLike): boolean {
	const { store } = ydoc as { store?: { pendingStructs?: unknown; pendingDs?: unknown } };
	return Boolean(store?.pendingStructs ?? store?.pendingDs);
}
/** A value and its note as `ymap` has them, or as it last had them while a change is waiting. */
function heldBy(ydoc: YDocLike, ymap: YMapLike, key: string): Kept {
	const text = ymap.get(key);
	if (typeof text !== 'string') {
		return (isWaiting(ydoc) && lastHeld.get(ymap)?.get(key)) || ymap;
	}
	hold(ymap, key, text, ymap.get(noteKey(key)));
	return ymap;
}
/**
 * Before a change is over: hold the values that came with it and were taken out in it, by a later
 * change that had arrived first and still waits. No page ever had those to read.
 */
export function holdAwaited(ydoc: YDocLike, slides: YArrayLike): void {
	if (!isWaiting(ydoc)) {
		return;
	}
	forEachItem(slides, (ymap) => {
		// Yjs keeps what was deleted until its observers have run.
		const items = (ymap as { _map?: Map<string, { content?: { getContent?: () => unknown[] } }> })
			._map;
		const last = (key: string): unknown => items?.get(key)?.content?.getContent?.().at(-1);
		for (const key of Object.keys(FIELDS)) {
			const text = last(key);
			if (typeof text === 'string') {
				hold(ymap, key, text, last(noteKey(key)));
			}
		}
	});
}
/** What `ymap` lacks only because a change has yet to arrive in full, by key. */
export function awaitedValues(ydoc: YDocLike, ymap: YMapLike): Map<string, unknown> {
	const all = isWaiting(ydoc) ? [...(lastHeld.get(ymap) ?? [])] : [];
	const held = all.filter(([key]) => ymap.get(key) === undefined);
	return new Map(held.flatMap(([, pair]) => [...pair]).filter(([, value]) => value !== undefined));
}

/**
 * The notes of a room as they are now; make one for each read or write of the deck. `skipped`:
 * edits to read the deck without.
 */
export function roomEdits(
	ydoc: YDocLike,
	slides?: YArrayLike,
	skipped?: ReadonlySet<string>,
): RoomEdits {
	const map = ydoc.getMap(YDOC_EDITS_KEY);
	const byValue = new Map<string, Notes>();
	/** Notes nobody reads: invalid ones, and those over the limit. The next edit takes them out. */
	const unread: string[] = [];
	const surplus: Notes = new Map();
	const limit = (notes: Notes): void => {
		if (notes.size > MAX_READ) {
			for (const [id, note] of newestFirst(notes).slice(MAX_READ)) {
				notes.delete(id);
				unread.push(id);
				surplus.set(id, note);
			}
		}
	};
	map.forEach((value, id) => {
		if (isNote(value)) {
			const notes = byValue.get(value.k) ?? new Map<string, Note>();
			byValue.set(value.k, notes.set(id, value));
			// Now and then, so that a room full of notes is not sorted as a whole.
			if (notes.size > 2 * MAX_READ) {
				limit(notes);
			}
		} else {
			unread.push(id);
		}
	});
	byValue.forEach(limit);
	/** By value, the last edit of this page among those over the limit that nobody built on. */
	const unseen = new Map<string, string>();
	if (surplus.size > 0 && ownEdits.has(ydoc)) {
		const continued = new Set(
			[surplus, ...byValue.values()].flatMap((notes) => [...notes.values()].flatMap(({ p }) => p)),
		);
		ownEditsOf(ydoc).notes.forEach((name, id) => {
			if (surplus.has(id) && !continued.has(id)) {
				unseen.set(name, id);
			}
		});
	}
	const cached = (!skipped && lastStates.get(ydoc)) || new Map<string, LastState>();
	if (!skipped) {
		lastStates.set(ydoc, cached);
	}
	const valueKey = ([slideId, elementId = '']: EditPlace, key: string): string =>
		JSON.stringify([slideId ?? null, elementId, key]);
	const textAt = (kept: Kept, key: string): string | undefined => {
		const value = kept.get(key);
		return typeof value === 'string' ? value : undefined;
	};

	/** The noted values as they were before this write, for items that it moves. */
	const before = new Map<string, Map<string, unknown>>();
	if (byValue.size > 0) {
		forEachItem(slides, (ymap, place) => {
			for (const key of Object.keys(FIELDS)) {
				const name = valueKey(place, key);
				if (byValue.has(name) && !before.has(name)) {
					const held = heldBy(ydoc, ymap, key);
					const keys = [key, noteKey(key)];
					before.set(name, new Map(keys.map((item) => [item, held.get(item)])));
				}
			}
		});
	}

	const erase = (id: string): void => map.delete(id);
	const remove = (notes: Notes, id: string): void => {
		notes.delete(id);
		erase(id);
	};
	/** The last edit written, for `finish`. */
	let written: string | undefined;
	const forget = (name: string): void => {
		const notes = byValue.get(name);
		[...(notes?.keys() ?? [])].forEach((id) => remove(notes!, id));
		byValue.delete(name);
		cached.delete(name);
	};
	const state = (kept: Kept, name: string, key: string): State | undefined => {
		const notes = byValue.get(name);
		if (!notes) {
			return undefined;
		}
		const raw = textAt(kept, key);
		const named = textAt(kept, noteKey(key));
		const list = [...notes.values()];
		const last = cached.get(name);
		if (
			last &&
			last.raw === raw &&
			last.named === named &&
			last.notes.length === list.length &&
			last.notes.every((note, index) => note === list[index])
		) {
			return last.state;
		}
		const found = stateOf(FIELDS[key]!, notes, raw, named, skipped);
		cached.set(name, { raw, named, notes: list, state: found });
		return found;
	};

	/**
	 * Take out the oldest notes when a value has too many. Never one that another is reached
	 * through, which would then count as open again; the order numbers come from peers and may lie.
	 * Nothing is put together: two people doing that at once would leave an edit there twice.
	 */
	const shorten = (notes: Notes, newest: string): void => {
		const lengthOf = ({ d, m }: Note): number =>
			d[1].length + d[2].length + (m ? m[1].length + m[2].length : 0);
		let length = [...notes.values()].reduce((sum, item) => sum + lengthOf(item), 0);
		while (notes.size > 1 && (notes.size > MAX_NOTES || length > MAX_NOTES_LENGTH)) {
			const others = newestFirst(notes)
				.reverse()
				.filter(([id]) => id !== newest);
			const [id, note] =
				others.find(([, { p }]) => !p.some((item) => notes.has(item))) ?? others[0]!;
			length -= lengthOf(note);
			remove(notes, id);
		}
	};
	/**
	 * `found` without the edits that were undone, or with those that were made again. `isStuck`: there
	 * was no place for one of them.
	 */
	const stepped = (
		field: string,
		notes: Notes,
		found: State,
		raw: string,
		left: string,
		edits: readonly string[],
		isRedo: boolean,
	): { text: string; isStuck: boolean } => {
		const texts = textsAround(notes, found.parents[0]!, raw);
		const { merging, idle } = ownEditsOf(ydoc);
		let { text } = found;
		let isStuck = false;
		for (const id of isRedo ? edits : [...edits].reverse()) {
			if (idle.delete(id)) {
				continue;
			}
			const [before, after] = [texts.before(id), texts.of(id)];
			if (before === undefined || after === undefined) {
				// Its note is gone, or an earlier editor wrote the text since: Yjs may still know. But
				// what it puts back is from before the changes of others that the edit merged.
				const known =
					left === raw || edits.some((edit) => merging.has(edit))
						? undefined
						: carryOver(field, raw, found.text, left, 'matched');
				return { text: known ?? text, isStuck: known === undefined };
			}
			const [from, to] = isRedo ? [before, after] : [after, before];
			// Written while the room showed no table there, as one half of a change had yet to arrive:
			// a table is never taken out by itself, only with its element.
			const isGap = to === '' && NEVER_EMPTY.has(field);
			const next = isGap
				? undefined
				: (carryOver(field, from, text, to, 'matched') ??
					carryOver(field, from, text, to, 'byPlace'));
			if (next === undefined) {
				isStuck = true;
				idle.add(id);
			}
			text = next ?? text;
		}
		return { text, isStuck };
	};
	const put = (ymap: YMapLike, key: string, value: string | undefined): void => {
		if (value === undefined) {
			ymap.delete(key);
		} else if (ymap.get(key) !== value) {
			ymap.set(key, value);
		}
	};
	/**
	 * A value and the note of it, both set anew and never deleted: of two people who write at one
	 * moment, Yjs then keeps both of the same one. A deletion would lose to their value, but its note
	 * could win, and a value beside another's note counts as an earlier editor's. '' is no value.
	 */
	const putNoted = (ymap: YMapLike, key: string, value: string | undefined, id: string): void => {
		ymap.set(key, value ?? '');
		ymap.set(noteKey(key), id);
		hold(ymap, key, value ?? '', id);
	};
	const add = (name: string, raw: string, found: State, next: string): string => {
		unread.splice(0).forEach(erase);
		const notes = byValue.get(name) ?? new Map<string, Note>();
		byValue.set(name, notes);
		const id = newMediaId().slice(0, 16);
		const note: Note = {
			k: name,
			// A peer's note may have the highest number there is.
			n: Math.min(MAX_ORDER, Math.max(0, ...[...notes.values()].map((item) => item.n)) + 1),
			p: found.parents,
			d: patchOf(found.text, next),
			h: hashOf(next),
			...(found.parents.length > 1 && { m: patchOf(raw, found.text) }),
		};
		notes.set(id, note);
		map.set(id, note);
		const own = ownEditsOf(ydoc);
		own.notes.set(id, name);
		own.stuck.delete(name);
		if (found.text !== raw) {
			own.merging.add(id);
		}
		shorten(notes, id);
		return id;
	};

	return {
		read(ymap, place, key, lost) {
			const kept = heldBy(ydoc, ymap, key);
			const raw = textAt(kept, key);
			if (raw === undefined && NEVER_EMPTY.has(FIELDS[key]!)) {
				return undefined;
			}
			const found = state(kept, valueKey(place, key), key);
			if (!found) {
				return raw || undefined;
			}
			const own = ownEdits.get(ydoc);
			const name = valueKey(place, key);
			const old = unseen.get(name);
			const left = [
				...found.dropped,
				...(old !== undefined && old !== kept.get(noteKey(key)) ? [old] : []),
				...(own?.stuck.has(name) ? [own.stuck.get(name)!] : []),
			];
			// One notice for one value, however many of its changes were left out.
			lost.push(...left.filter((id) => own?.notes.has(id)).slice(-1));
			return found.text || undefined;
		},
		write(ymap, place, key, next, isNew = false) {
			const name = valueKey(place, key);
			const kept: Kept | undefined = isNew ? before.get(name) : heldBy(ydoc, ymap, key);
			if (!kept) {
				// A new item: what was noted for one of the same id before it is not about this one.
				forget(name);
				if (next !== undefined) {
					ymap.set(key, next);
					hold(ymap, key, next, undefined);
				}
				return;
			}
			const raw = textAt(kept, key) ?? '';
			const found = state(kept, name, key) ?? {
				text: raw,
				parents: [`~${hashOf(raw)}`],
				dropped: [],
			};
			let id = textAt(kept, noteKey(key));
			const isChanged = found.text !== (next ?? '') || found.text !== raw;
			if (isChanged) {
				id = add(name, raw, found, next ?? '');
				written = id;
			} else if (!isNew) {
				return;
			}
			if (id !== undefined) {
				putNoted(ymap, key, next, id);
			} else if (next !== undefined) {
				ymap.set(key, next);
			}
		},
		clear() {
			[...byValue.keys()].forEach(forget);
			unread.splice(0).forEach(erase);
		},
		finish(current, origin) {
			if (written !== undefined) {
				const { sessions } = ownEditsOf(ydoc);
				const session = sessions.get(origin) ?? newMediaId().slice(0, 16);
				sessions.set(origin, session);
				ydoc.getMap(YDOC_EDIT_STEPS_KEY).set(session, written);
				written = undefined;
			}
			if (byValue.size <= MAX_GONE) {
				return;
			}
			const present = new Set<string>();
			forEachItem(current, (_ymap, place) => {
				Object.keys(FIELDS).forEach((key) => present.add(valueKey(place, key)));
			});
			const gone = [...byValue.keys()].filter((name) => !present.has(name));
			gone.slice(0, -MAX_GONE).forEach(forget);
		},
		undone(current, { edits, isRedo }, except) {
			if (byValue.size === 0) {
				return;
			}
			const done = new Set<string>();
			forEachItem(current, (ymap, place) => {
				for (const [key, field] of Object.entries(FIELDS)) {
					const name = valueKey(place, key);
					const notes = byValue.get(name);
					if (!notes || done.has(name) || except?.has(String(place[0]))) {
						continue;
					}
					done.add(name);
					const mark = noteKey(key);
					// An item that the undo brought back has only what it has now.
					const held = heldBy(ydoc, ymap, key);
					const was: Kept = before.get(name) ?? new Map([key, mark].map((k) => [k, held.get(k)]));
					const kept = textAt(was, key);
					const found = state(was, name, key);
					if (!found) {
						continue;
					}
					const changed = edits.flatMap(([id, value]) => (value === name ? [id] : []));
					const raw = kept ?? '';
					const left = textAt(ymap, key) || (NEVER_EMPTY.has(field) ? raw : '');
					ownEdits.get(ydoc)?.stuck.delete(name);
					const { text: next, isStuck } = stepped(field, notes, found, raw, left, changed, isRedo);
					if (next === found.text && !isStuck) {
						put(ymap, key, kept);
						put(ymap, mark, textAt(was, mark));
					} else {
						// An undo that found no place is noted as well, so that this page reads its notice.
						const id = add(name, raw, found, next);
						if (isStuck) {
							ownEditsOf(ydoc).stuck.set(name, id);
						}
						putNoted(ymap, key, next, id);
					}
				}
			});
		},
	};
}

/**
 * Call `onChange` for changes that reach the notes only: an edit to an item somebody else moved at
 * that moment is lost with the old copy of it, and only its note says what it was.
 */
export function observeEdits(
	ydoc: YDocLike,
	slides: YArrayLike,
	onChange: YDeepObserver,
): () => void {
	const map = ydoc.getMap(YDOC_EDITS_KEY) as YMapLike & {
		observeDeep?: (handler: YDeepObserver) => void;
		unobserveDeep?: (handler: YDeepObserver) => void;
	};
	// Deep observers run last. Before that Yjs has not listed every changed parent, and an array it
	// has yet to announce may find its items by places from before the change.
	const handler: YDeepObserver = (events, transaction) => {
		const { changedParentTypes } = (transaction ?? {}) as {
			changedParentTypes?: Map<unknown, unknown>;
		};
		if (!changedParentTypes?.has(slides)) {
			onChange(events, transaction);
		}
	};
	map.observeDeep?.(handler);
	return () => map.unobserveDeep?.(handler);
}
