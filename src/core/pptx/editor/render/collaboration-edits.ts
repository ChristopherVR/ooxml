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
 * one that does not fit the text it claims to continue is not used.
 */
import { newMediaId } from './collaboration-media-token';
import { rebaseField } from './collaboration-rebase';
import type { YArrayLike, YDeepObserver, YDocLike, YMapLike } from './collaboration-sync';
import { commonPrefixLength, commonSuffixLength } from './collaboration-text-merge';

export const YDOC_EDITS_KEY = 'pptx:edits';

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

export const isLoggedKey = (key: string): boolean => key in FIELDS;
const noteKey = (key: string): string => `${key}~`;
/** Whether `key` names the note of a value; no field of the deck. */
export const isEditNoteKey = (key: string): boolean =>
	key.endsWith('~') && isLoggedKey(key.slice(0, -1));

/** Two different 32-bit sums and the length. It finds a text again; it protects nothing. */
function hashOf(text: string): string {
	let [a, b] = [0x811c9dc5, 0x1000193];
	for (let index = 0; index < text.length; index++) {
		const code = text.charCodeAt(index);
		a = Math.imul(a ^ code, 0x01000193);
		b = Math.imul(b ^ code, 0x9e3779b1) ^ (b >>> 15);
	}
	return `${(a >>> 0).toString(36)}.${(b >>> 0).toString(36)}.${text.length.toString(36)}`;
}

function patchOf(from: string, to: string): Patch {
	const start = commonPrefixLength(from, to);
	const end = commonSuffixLength(from, to, start);
	return [start, from.slice(start, from.length - end), to.slice(start, to.length - end)];
}

/** `text` with the patch applied, or undefined when it does not fit. */
function patched(text: string | undefined, patch: Patch | undefined): string | undefined {
	if (text === undefined || !patch) {
		return text;
	}
	const [at, removed, added] = patch;
	return text.startsWith(removed, at) && text.length + added.length <= MAX_TEXT_LENGTH
		? text.slice(0, at) + added + text.slice(at + removed.length)
		: undefined;
}
const unpatched = (text: string | undefined, patch: Patch | undefined): string | undefined =>
	patched(text, patch && [patch[0], patch[2], patch[1]]);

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
		n! < MAX_ORDER &&
		Array.isArray(p) &&
		p.length > 0 &&
		p.length <= MAX_NOTES &&
		p.every((id) => typeof id === 'string') &&
		isPatch(d) &&
		(m === undefined || isPatch(m)) &&
		typeof h === 'string'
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

const nameOf = (ids: readonly string[]): string =>
	ids.length === 1 ? ids[0]! : JSON.stringify([...ids].sort());

const parse = (text: string): unknown => (text === '' ? undefined : JSON.parse(text));

/** Merge the changes that the text a room kept does not include. */
function mergeOpen(
	field: string,
	notes: Notes,
	heads: readonly string[],
	current: string,
	raw: string,
	known: Set<string>,
): { text: string; dropped: string[] } {
	/** The texts of the states before the kept one, by state, or by the states merged in it. */
	const states = new Map<string, string>();
	let before: string | undefined = raw;
	for (let id = current; before !== undefined && !states.has(id);) {
		states.set(id, before);
		const note = notes.get(id);
		if (!note) {
			break;
		}
		before = unpatched(before, note.d);
		if (before !== undefined && note.p.length > 1) {
			states.set(nameOf(note.p), before);
			before = unpatched(before, note.m);
		}
		id = note.p[0]!;
	}
	let text = raw;
	const dropped: string[] = [];
	for (const [index, head] of heads.entries()) {
		// Back from the change to a state that the text has been through.
		const chain: string[] = [];
		let base: string | undefined;
		let own: string | undefined;
		for (let id = head; notes.has(id) && !chain.includes(id);) {
			const { p, m } = notes.get(id)!;
			chain.push(id);
			base = states.get(nameOf(p));
			own = base;
			if (base !== undefined || (p.length > 1 && p.every((parent) => known.has(parent)))) {
				break;
			}
			id = p[0]!;
			base = states.get(id);
			if (base !== undefined) {
				own = patched(base, m);
				break;
			}
		}
		if (index >= MAX_MERGES) {
			own = undefined;
		}
		for (let at = chain.length - 1; at >= 0; at--) {
			const { p, m, d } = notes.get(chain[at]!)!;
			own = patched(at === chain.length - 1 ? own : patched(own, p.length > 1 ? m : undefined), d);
			if (own !== undefined) {
				states.set(chain[at]!, own);
			}
			known.add(chain[at]!);
		}
		if (base === undefined || own === undefined) {
			dropped.push(head);
		} else if (text === base) {
			text = own;
		} else if (own !== base && own !== text) {
			const merged = rebaseField(field, parse(base), parse(text), parse(own));
			if (merged) {
				text = JSON.stringify(merged.value) ?? '';
			} else {
				dropped.push(head);
			}
		}
	}
	return { text, dropped };
}

function stateOf(
	field: string,
	notes: Notes,
	raw: string | undefined,
	named: string | undefined,
): State {
	const text = raw ?? '';
	const hash = hashOf(text);
	const newestFirst = [...notes].sort(([a, x], [b, y]) => y.n - x.n || (a < b ? 1 : -1));
	const isNamed = named !== undefined && notes.get(named)?.h === hash;
	// Written by an editor that keeps no notes, or before there were any.
	const current = isNamed
		? named
		: ((named === undefined ? newestFirst.find(([, note]) => note.h === hash)?.[0] : undefined) ??
			`~${hash}`);
	const isForeign = named !== undefined && !isNamed;
	const known = ancestorsOf(notes, isForeign ? [current, named] : [current]);
	const open = newestFirst.reverse().filter(([id]) => !known.has(id));
	const continued = new Set(open.flatMap(([, note]) => note.p));
	const heads = open.map(([id]) => id).filter((id) => !continued.has(id));
	const parents = [current, ...(isForeign ? [named] : []), ...heads].slice(0, MAX_NOTES);
	if (heads.length === 0 || isForeign) {
		return { text, parents, dropped: [] };
	}
	try {
		return { ...mergeOpen(field, notes, heads, current, text, known), parents };
	} catch {
		return { text, parents, dropped: heads };
	}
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
}

/** The notes of a room as they are now; make one for each read or write of the deck. */
export function roomEdits(ydoc: YDocLike, slides?: YArrayLike): RoomEdits {
	const map = ydoc.getMap(YDOC_EDITS_KEY);
	const byValue = new Map<string, Notes>();
	map.forEach((value, id) => {
		if (isNote(value)) {
			const notes = byValue.get(value.k) ?? new Map<string, Note>();
			byValue.set(value.k, notes.set(id, value));
		}
	});
	const valueKey = ([slideId, elementId = '']: EditPlace, key: string): string =>
		JSON.stringify([slideId ?? null, elementId, key]);
	const textAt = (kept: Kept | undefined, key: string): string | undefined => {
		const value = kept?.get(key);
		return typeof value === 'string' ? value : undefined;
	};

	/** The noted values as they were before this write, for items that it moves. */
	const before = new Map<string, Map<string, unknown>>();
	const remember = (ymap: YMapLike, place: EditPlace): void => {
		for (const key of Object.keys(FIELDS)) {
			const name = valueKey(place, key);
			if (byValue.has(name) && !before.has(name)) {
				const keys = [key, noteKey(key)];
				before.set(name, new Map(keys.map((item) => [item, ymap.get(item)])));
			}
		}
	};
	if (byValue.size > 0) {
		for (const slide of (slides?.toArray() ?? []) as YMapLike[]) {
			const slideId = slide.get('id') as string | undefined;
			remember(slide, [slideId]);
			for (const element of ((slide.get('elements') as YArrayLike | undefined)?.toArray() ??
				[]) as YMapLike[]) {
				remember(element, [slideId, element.get('id') as string]);
			}
		}
	}

	const remove = (notes: Notes, id: string): void => {
		notes.delete(id);
		map.delete(id);
	};
	const state = (kept: Kept, name: string, key: string): State | undefined => {
		const notes = byValue.get(name);
		return notes && stateOf(FIELDS[key]!, notes, textAt(kept, key), textAt(kept, noteKey(key)));
	};
	const add = (name: string, key: string, raw: string, found: State, next: string): string => {
		const notes = byValue.get(name) ?? new Map<string, Note>();
		byValue.set(name, notes);
		const id = newMediaId().slice(0, 16);
		const note: Note = {
			k: name,
			n: Math.max(0, ...[...notes.values()].map((item) => item.n)) + 1,
			p: found.parents,
			d: patchOf(found.text, next),
			h: hashOf(next),
			...(found.parents.length > 1 && { m: patchOf(raw, found.text) }),
		};
		notes.set(id, note);
		map.set(id, note);
		const own = ownNotes.get(ydoc) ?? new Set();
		ownNotes.set(ydoc, own.add(id));
		// The oldest go first, so that no note outlives the one that includes it.
		const lengthOf = ({ d, m }: Note): number =>
			d[1].length + d[2].length + (m ? m[1].length + m[2].length : 0);
		let length = [...notes.values()].reduce((sum, item) => sum + lengthOf(item), 0);
		for (const [old, item] of [...notes].sort(([, a], [, b]) => a.n - b.n)) {
			if (old === id || (notes.size <= MAX_NOTES && length <= MAX_NOTES_LENGTH)) {
				break;
			}
			length -= lengthOf(item);
			remove(notes, old);
		}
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
			lost.push(...found.dropped.filter((id) => own?.has(id)));
			return found.text === (raw ?? '') ? raw : found.text || undefined;
		},
		write(ymap, place, key, next, isNew = false) {
			const name = valueKey(place, key);
			const notes = byValue.get(name);
			const kept: Kept | undefined = isNew ? before.get(name) : ymap;
			if (!kept) {
				// A new item: what was noted for one of the same id before it is not about this one.
				[...(notes?.keys() ?? [])].forEach((id) => remove(notes!, id));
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
				id = add(name, key, raw, found, next ?? '');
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
			for (const notes of byValue.values()) {
				[...notes.keys()].forEach((id) => remove(notes, id));
			}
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
