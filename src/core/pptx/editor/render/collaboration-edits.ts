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
 * The noted edits their authors did not undo, by note. An undo manager tracks this map and not the
 * notes, which others build on: undoing an edit takes it out here and notes one more change.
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

/** Notes kept for one value; an edit older than all of them is no longer merged. */
const MAX_NOTES = 32;
const MAX_NOTES_LENGTH = 500_000;
const MAX_TEXT_LENGTH = 8_000_000;
const MAX_MERGES = 16;
/** Notes read for one value, the newest: what a few people wrote while none saw the others. */
const MAX_READ = 128;
/** Values of deleted items that keep their notes. */
const MAX_GONE = 64;
/** Characters looked at to merge one value. */
const MAX_WORK = 48_000_000;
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
	/** It holds older notes too, so it no longer tells one edit. */
	s?: true;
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
	/** Whether so much text may still be looked at. */
	spend: (length: number) => boolean;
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
	return { of, before: (id) => unpatched(of(id), notes.get(id)?.d), spend };
}

/** The change from `base` to `own`, made to `text`; undefined when there is no place for it. */
function carryOver(field: string, base: string, text: string, own: string): string | undefined {
	try {
		const from = parse(base);
		// No comments are an empty list next to some.
		const value = parse(own) ?? (Array.isArray(from) ? [] : undefined);
		if (text === base) {
			return own;
		}
		const merged = rebaseField(field, from, parse(text), value);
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
		const merged: string | undefined =
			own !== undefined &&
			base !== undefined &&
			(text === base || (++merges <= MAX_MERGES && texts.spend(2 * text.length)))
				? carryOver(field, base, text, own)
				: undefined;
		if (merged === undefined) {
			dropped.push(last);
		} else {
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
	// Written by an editor that keeps no notes, or before there were any.
	const current = isNamed
		? named
		: ((named === undefined ? newest.find(([, note]) => note.h === hash)?.[0] : undefined) ??
			`~${hash}`);
	const isForeign = named !== undefined && !isNamed;
	const known = ancestorsOf(notes, isForeign ? [current, named] : [current]);
	const open = newest.reverse().filter(([id]) => !known.has(id));
	const continued = new Set(open.flatMap(([, note]) => note.p));
	const heads = open.map(([id]) => id).filter((id) => !continued.has(id));
	const parents = [current, ...(isForeign ? [named] : []), ...heads].slice(0, MAX_NOTES);
	return heads.length === 0 || isForeign
		? { text, parents, dropped: [] }
		: { ...mergeOpen(field, notes, open, current, text, skipped), parents };
}

/** What this page wrote, so that it can say so when one of its changes finds no place. */
const ownNotes = new WeakMap<object, Set<string>>();

type Kept = Pick<YMapLike, 'get'>;

/** The slide and element a value belongs to; no element for the slide's own. */
export type EditPlace = readonly [slideId: string | undefined, elementId?: string];

export interface RoomEdits {
	/** The text of a value with everyone's changes; `lost` gets those of this page with no place. */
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
	/** Forget what was noted for items that `slides` lost, but for the last ones: Undo may follow. */
	prune: (slides: YArrayLike) => void;
	/**
	 * Note what an undo or redo, run after these notes were read, did to the values: to everyone it
	 * is one more change. What others changed at that moment, which it could not see, stays.
	 * `except`: slides that were written anew since, as they should be.
	 */
	undone: (slides: YArrayLike, steps: ReadonlySet<string>, except?: ReadonlySet<string>) => void;
	/** The noted edits that count, for `undone` to tell which of them the undo or redo changed. */
	steps: () => Set<string>;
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
 * The notes of a room as they are now; make one for each read or write of the deck. `skipped`:
 * edits to read the deck without.
 */
export function roomEdits(
	ydoc: YDocLike,
	slides?: YArrayLike,
	skipped?: ReadonlySet<string>,
): RoomEdits {
	const map = ydoc.getMap(YDOC_EDITS_KEY);
	const stepMap = ydoc.getMap(YDOC_EDIT_STEPS_KEY);
	const byValue = new Map<string, Notes>();
	/** Notes nobody reads: invalid ones, and those over the limit. The next edit takes them out. */
	const unread: string[] = [];
	const limit = (notes: Notes): void => {
		if (notes.size > MAX_READ) {
			for (const [id] of newestFirst(notes).slice(MAX_READ)) {
				notes.delete(id);
				unread.push(id);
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
					const keys = [key, noteKey(key)];
					before.set(name, new Map(keys.map((item) => [item, ymap.get(item)])));
				}
			}
		});
	}

	const erase = (id: string): void => {
		map.delete(id);
		stepMap.delete(id);
	};
	const remove = (notes: Notes, id: string): void => {
		notes.delete(id);
		erase(id);
	};
	const steps = (): Set<string> => {
		const ids = new Set<string>();
		stepMap.forEach((_value, id) => ids.add(id));
		return ids;
	};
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

	/** Keep the notes of a value few: the oldest become part of the one that continues them. */
	const shorten = (notes: Notes, newest: string, text: string): void => {
		const sizeOf = (patch?: Patch): number => (patch ? patch[1].length + patch[2].length : 0);
		const lengthOf = ({ d, m }: Note): number => sizeOf(d) + sizeOf(m);
		let length = [...notes.values()].reduce((sum, item) => sum + lengthOf(item), 0);
		const texts = textsAround(notes, newest, text);
		for (const [id] of newestFirst(notes).reverse()) {
			if (notes.size <= MAX_NOTES && length <= MAX_NOTES_LENGTH) {
				return;
			}
			if (id === newest) {
				continue;
			}
			const note = notes.get(id)!;
			length -= lengthOf(note);
			const [next, other] = [...notes].filter(([, { p }]) => p.includes(id));
			if (next && !other && next[1].p.length === 1) {
				const [start, end] = [texts.before(id), texts.of(next[0])];
				const d = start === undefined || end === undefined ? undefined : patchOf(start, end);
				if (d && sizeOf(d) <= MAX_NOTES_LENGTH / 8) {
					const { k, n, h } = next[1];
					const both: Note = { k, n, p: note.p, d, h, s: true, ...(note.m && { m: note.m }) };
					length += lengthOf(both) - lengthOf(next[1]);
					notes.set(next[0], both);
					map.set(next[0], both);
				}
			}
			remove(notes, id);
		}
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
		const own = ownNotes.get(ydoc) ?? new Set();
		ownNotes.set(ydoc, own.add(id));
		shorten(notes, id, next);
		return id;
	};

	return {
		read(ymap, place, key, lost) {
			const raw = textAt(ymap, key);
			const found = state(ymap, valueKey(place, key), key);
			if (!found) {
				return raw;
			}
			const own = ownNotes.get(ydoc);
			// One notice for one value, however many of its changes were left out.
			lost.push(...found.dropped.filter((id) => own?.has(id)).slice(-1));
			return found.text === (raw ?? '') ? raw : found.text || undefined;
		},
		write(ymap, place, key, next, isNew = false) {
			const name = valueKey(place, key);
			const kept: Kept | undefined = isNew ? before.get(name) : ymap;
			if (!kept) {
				// A new item: what was noted for one of the same id before it is not about this one.
				forget(name);
				if (next !== undefined) {
					ymap.set(key, next);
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
				stepMap.set(id, true);
			} else if (!isNew) {
				return;
			}
			if (next !== undefined) {
				ymap.set(key, next);
			} else if (!isNew) {
				ymap.delete(key);
			}
			if (id !== undefined) {
				ymap.set(noteKey(key), id);
			}
		},
		clear() {
			[...byValue.keys()].forEach(forget);
			unread.splice(0).forEach(erase);
		},
		prune(current) {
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
		steps,
		undone(current, earlier, except) {
			if (before.size === 0) {
				return;
			}
			const done = new Set<string>();
			const now = steps();
			/** The edits it took back, the last one first, and then those it made again. */
			const changed = (notes: Notes): string[] => {
				const ids = newestFirst(notes).map(([id]) => id);
				return [
					...ids.filter((id) => earlier.has(id) && !now.has(id)),
					...ids.reverse().filter((id) => now.has(id) && !earlier.has(id)),
				];
			};
			forEachItem(current, (ymap, place) => {
				for (const [key, field] of Object.entries(FIELDS)) {
					const name = valueKey(place, key);
					const was = before.get(name);
					if (!was || done.has(name) || except?.has(String(place[0]))) {
						continue;
					}
					done.add(name);
					const raw = textAt(was, key) ?? '';
					const left = textAt(ymap, key) ?? '';
					const mark = textAt(was, noteKey(key));
					const found = state(was, name, key);
					const notes = byValue.get(name);
					if (!found || !notes) {
						continue;
					}
					let next = found.text;
					if (left !== raw) {
						next = found.text === raw ? left : (carryOver(field, raw, next, left) ?? next);
					} else {
						// Somebody else wrote the text since, which Yjs leaves alone: only the notes tell
						// what the edit was.
						const texts = textsAround(notes, found.parents[0]!, raw);
						for (const id of changed(notes)) {
							const [before, after] = [texts.before(id), texts.of(id)];
							if (before !== undefined && after !== undefined && !notes.get(id)!.s) {
								const [from, to] = now.has(id) ? [before, after] : [after, before];
								next = carryOver(field, from, next, to) ?? next;
							}
						}
						if (next === found.text) {
							if (mark !== undefined && textAt(ymap, noteKey(key)) !== mark) {
								ymap.set(noteKey(key), mark);
							}
							continue;
						}
					}
					const id = add(name, raw, found, next);
					if (next === '') {
						ymap.delete(key);
					} else if (next !== left) {
						ymap.set(key, next);
					}
					ymap.set(noteKey(key), id);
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
		observe?: (handler: YDeepObserver) => void;
		unobserve?: (handler: YDeepObserver) => void;
	};
	const handler: YDeepObserver = (events, transaction) => {
		const { changedParentTypes } = (transaction ?? {}) as {
			changedParentTypes?: Map<unknown, unknown>;
		};
		if (!changedParentTypes?.has(slides)) {
			onChange(events, transaction);
		}
	};
	map.observe?.(handler);
	return () => map.unobserve?.(handler);
}
