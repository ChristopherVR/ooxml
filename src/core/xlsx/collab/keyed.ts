// Lists of objects (comments, rules, tables, charts, ...) as keyed entries of a shared map, so
// concurrent edits to different items both survive and an edit to one item replaces only its
// entry. The model has no ids for these items, so identity is tracked per binding: an item keeps
// the key it was written or read with (`PartIds`); a copy of an item (history restores clones) is
// matched by exact content, then by a natural key (a part name, a cell address). An entry is
// `{ i, d }`: `i` the position (ties broken by key) and `d` the plain JSON item.
import * as Y from 'yjs';
import type { CellRange } from '../address';
import { isRecord, jsonEqual } from './schema';
import { hash53 } from './styles';
import { isFit, isJson, jsonText } from '../share/checks';
import { isGroup, isMovedLinks, splitLinks, withMovedLinks } from '../share/group-links';

/** The writer's Yjs client, and its clock when the transaction began and now. */
export interface WriteClocks {
	client: number;
	from: number;
	to: number;
}

/** What the running transaction did to the cells of the sheet the items are on. */
export interface WrittenCells {
	/** The cells whose value changed, by address. */
	written: ReadonlySet<string>;
	/** How many cells of a range have a value. */
	filled: (range: CellRange) => number;
}

export interface PartSpec<T extends object> {
	/** The plain JSON of an item; undefined leaves the item out of the shared state. */
	encode: (item: T) => unknown;
	/**
	 * A bounded entry with attachments is checked before content matching. If its replacement
	 * is incomplete, return the item to keep on screen without publishing its stale contents.
	 */
	admit?: (raw: unknown, local?: T) => boolean | T;
	/** A deletion or smaller replacement could make a skipped item fit. */
	overLimit?: boolean;
	/**
	 * The item of an entry, or undefined when the entry is malformed. A field left out of an item
	 * that is otherwise kept is named to `refuse`.
	 */
	decode: (raw: unknown, refuse?: RefuseValue, local?: T) => T | undefined;
	/** When set, the entry key is derived from the content (at most one entry per key). */
	fixedKey?: (encoded: unknown) => string;
	/**
	 * The fields, in the order, that tell whether two items are the same: those that every release
	 * of a room writes. Without it that is the item as it is encoded.
	 */
	plain?: (encoded: unknown) => unknown;
	/** Matches a copy to its entry when neither identity nor content do. */
	natural?: (encoded: unknown) => string | undefined;
	/**
	 * The value to store for `encoded` where the room has `known`, given the clocks the running
	 * transaction used so far. It may note them on the item, so that encoding it again is equal.
	 */
	stamp?: (
		encoded: unknown,
		known: unknown,
		item: T,
		clocks: WriteClocks & Partial<WrittenCells>,
	) => unknown;
	/** Takes over from the room what `stamp` noted, when `item` is the same as `raw` but for that. */
	follow?: (item: T, encoded: unknown, raw: unknown) => boolean;
	/** Carries what only the local package knows (a part name) onto a decoded item. */
	adopt?: (decoded: T, local: T | undefined) => void;
	/** An item that comes back (an undone delete) is adopted from the one it was here. */
	recall?: boolean;
	/** The item that this peer kept to itself while it could not read the entry, now the entry's. */
	twin?: (raw: unknown) => T | undefined;
}

/** The name of an encoded item, as its natural key. */
export const nameOf = (encoded: unknown): string | undefined =>
	isRecord(encoded) && typeof encoded.name === 'string' ? encoded.name : undefined;

/** An entry of a drawing of this kind, with a place on the sheet. */
export const isDrawing = (raw: unknown, kind: string): raw is Record<string, unknown> =>
	isRecord(raw) && raw.kind === kind && isRecord(raw.anchor) && isRecord(raw.anchor.from);

/** Puts what only the local package knows of an item onto the decoded one. */
export const keepLocal =
	<T extends object>(keys: readonly (keyof T)[]) =>
	(decoded: T, local: T | undefined): void => {
		for (const key of keys) if (local?.[key] !== undefined) decoded[key] = local[key];
	};

/** The entries of one sheet inside a part map shared by every sheet (keys `${sheetKey}/${item}`). */
export class PrefixStore {
	private readonly prefix: string;

	constructor(
		private readonly map: Y.Map<unknown>,
		sheetKey: string,
	) {
		this.prefix = `${sheetKey}/`;
	}

	*entries(): IterableIterator<[string, unknown]> {
		for (const [key, value] of this.map.entries())
			if (key.startsWith(this.prefix)) yield [key.slice(this.prefix.length), value];
	}

	has(key: string): boolean {
		return this.map.has(this.prefix + key);
	}

	keys(): string[] {
		return [...this.entries()].map(([key]) => key);
	}

	clocks(): WriteClocks {
		const { doc } = this.map;
		if (!doc) return { client: 0, from: 0, to: 0 };
		const client = doc.clientID;
		const to = Y.getState(doc.store, client);
		// A client that has written nothing yet is not in the state.
		const from = doc._transaction ? (doc._transaction.beforeState.get(client) ?? 0) : to;
		return { client, from, to };
	}

	delete(key: string): void {
		this.map.delete(this.prefix + key);
	}

	get(key: string): unknown {
		return this.map.get(this.prefix + key);
	}

	/** Sets `key` only when its JSON value differs. */
	setIfChanged(key: string, value: unknown): void {
		if (!jsonEqual(this.map.get(this.prefix + key), value)) this.map.set(this.prefix + key, value);
	}
}

/** What reading and writing a list needs of where its entries are. */
export type KeyedStore = Pick<
	PrefixStore,
	'entries' | 'has' | 'keys' | 'clocks' | 'delete' | 'setIfChanged'
>;

const PLACE = '@';
const MEMBER = '+';
const BESIDE = '~';

/**
 * A list of drawings with two values per item: `key` what it is, `key@` its place `{ i, a }` (the
 * order and the anchor). Someone moves a drawing, or inserts rows above it, while another person
 * changes its text: both stay. An embedded document can replace both values in one edit (new
 * contents with a new size), so its separate membership key lets a simultaneous delete still win.
 * `key~` is what earlier releases cannot take in either of them: how a control goes with the cells
 * (`editAs`) and where the links of the shapes in a group went (`group-links.ts`). They skip that
 * key, where they would refuse the item for one more field, and do not lose it when they move the
 * drawing, as they would in the place. What a later release wrote there is ignored and left.
 */
export class PlacedStore extends PrefixStore {
	constructor(
		map: Y.Map<unknown>,
		sheetKey: string,
		private readonly membership = false,
	) {
		super(map, sheetKey);
	}

	override *entries(): IterableIterator<[string, unknown]> {
		for (const [key, content] of super.entries()) {
			if (this.membership && this.get(key + MEMBER) !== true) continue;
			const place = key.endsWith(PLACE) ? undefined : this.get(key + PLACE);
			if (!isRecord(place) || !isRecord(content)) continue;
			const beside = this.get(key + BESIDE);
			const fit = isFit(beside) ? { editAs: beside } : {};
			const now = withMovedLinks(content, beside);
			yield [key, { i: place.i, d: { ...now, anchor: place.a, ...fit } }];
		}
	}

	override has(key: string): boolean {
		return super.has(key) || super.has(key + PLACE) || (this.membership && super.has(key + MEMBER));
	}

	override delete(key: string): void {
		super.delete(key);
		super.delete(key + PLACE);
		super.delete(key + BESIDE);
		if (this.membership) super.delete(key + MEMBER);
	}

	/** Moving an item whose new bytes are missing must leave its content reference intact. */
	move(key: string, anchor: unknown): void {
		const place = this.get(key + PLACE);
		if (isRecord(place))
			super.setIfChanged(key + PLACE, { i: place.i, a: structuredClone(anchor) });
	}

	/** Whether the room has the drawing of this key, and nothing on how it goes with the cells. */
	lacksFit(key: string): boolean {
		return super.has(key) && !super.has(key + BESIDE);
	}

	/** Notes how the control of an entry goes with the cells, unless a later release has. */
	noteFit(key: string, editAs: unknown): void {
		const beside = this.get(key + BESIDE);
		if (beside === undefined || isFit(beside)) super.setIfChanged(key + BESIDE, editAs);
	}

	override setIfChanged(key: string, value: unknown): void {
		const { i, d } = value as { i: number; d: Record<string, unknown> };
		const { anchor, editAs, ...content } = d;
		const beside = this.get(key + BESIDE);
		if (isGroup(content)) {
			const isKnown = beside === undefined || isMovedLinks(beside);
			const split = isKnown ? splitLinks(content, this.get(key), beside) : { content };
			super.setIfChanged(key, split.content);
			if (split.moved) super.setIfChanged(key + BESIDE, split.moved);
			else if (isKnown) super.delete(key + BESIDE);
		} else super.setIfChanged(key, content);
		super.setIfChanged(key + PLACE, { i, a: anchor });
		if (editAs !== undefined) this.noteFit(key, editAs);
		if (this.membership) super.setIfChanged(key + MEMBER, true);
	}
}

/** Entries that were read and left out here: written by a later build, malformed or too many. */
export const unreadEntries = (store: PrefixStore, ids: PartIds): ReadonlySet<string> =>
	new Set(ids.read ? store.keys().filter((key) => !ids.byKey.has(key)) : []);

/** Item identity of one part of one sheet. */
export class PartIds {
	readonly byItem = new WeakMap<object, string>();
	readonly byKey = new Map<string, object>();
	/** Items that left the list, for `recall`. */
	readonly gone = new Map<string, object>();
	/** Last position shown for a drawing whose replacement contents could not be read. */
	readonly incomplete = new Map<string, unknown>();
	overLimit = false;
	/** The entries were read: one that is not in `byKey` is left out here, not deleted here. */
	read = false;

	set(item: object, key: string): void {
		this.byItem.set(item, key);
		this.byKey.set(key, item);
	}

	pendingKey(item: object): string | undefined {
		const key = this.byItem.get(item);
		return key !== undefined && this.incomplete.has(key) && this.byKey.get(key) === item
			? key
			: undefined;
	}
}

interface Entry {
	i: number;
	d: unknown;
}

const isEntry = (raw: unknown): raw is Entry =>
	isRecord(raw) && typeof raw.i === 'number' && Number.isFinite(raw.i) && 'd' in raw;

/** The natural key of an item. A peer can have written anything as one: only an object has a key. */
const naturalOf = <T extends object>(spec: PartSpec<T>, encoded: unknown): string | undefined => {
	const key: unknown = isRecord(encoded) && (spec.natural ?? spec.fixedKey)?.(encoded);
	return typeof key === 'string' ? key : undefined;
};

/** Equal for two items of equal content. */
const textOf = <T extends object>(spec: PartSpec<T>, encoded: unknown): string =>
	jsonText(spec.plain ? spec.plain(encoded) : encoded)!;

export function push<K, V>(index: Map<K, V[]>, key: K, value: V): void {
	const list = index.get(key);
	if (list) list.push(value);
	else index.set(key, [value]);
}

/**
 * The `i` of each item. Entries keep the `i` they have while the list order still agrees with it
 * (rewriting an untouched entry would resurrect it when a peer deleted it at the same time); new
 * items get a value between their neighbours. Only a reordering renumbers everything.
 */
function positions(keys: readonly (string | undefined)[], known: Map<string, number>): number[] {
	const renumber = keys.map((_key, n) => n);
	const current = keys.map((key) => (key === undefined ? undefined : known.get(key)));
	let last: number | undefined;
	let lastKey = '';
	for (const [n, value] of current.entries()) {
		const key = keys[n] ?? '';
		if (value === undefined) continue;
		if (last !== undefined && !(last < value || (last === value && lastKey < key))) return renumber;
		last = value;
		lastKey = key;
	}
	const out: number[] = [];
	for (let n = 0; n < current.length; n++) {
		const value = current[n];
		if (value !== undefined) {
			out.push(value);
			continue;
		}
		const low = out[n - 1];
		const high = current.slice(n + 1).find((v) => v !== undefined);
		const next =
			high === undefined ? (low ?? -1) + 1 : low === undefined ? high - 1 : (low + high) / 2;
		if ((low !== undefined && next <= low) || (high !== undefined && next >= high)) return renumber;
		out.push(next);
	}
	return out;
}

export interface WriteOptions {
	mint: () => string;
	/** Keys of entries that are not this peer's to say anything about: left as they are. */
	keep?: ReadonlySet<string>;
	/**
	 * Adds what this peer had of its own to a list the room only now shares: no entry is taken for
	 * another item or deleted, and two peers that opened the same file add its items once.
	 */
	own?: boolean;
	cells?: WrittenCells;
}

/** Tables and PivotTables have a name of their own in a workbook; drawings often share one. */
const ownKey = (encoded: unknown, text: string): string => {
	const name = isRecord(encoded) && !('anchor' in encoded) ? nameOf(encoded) : undefined;
	return `=${hash53(name?.toLowerCase() ?? text).toString(36)}`;
};

/** Told about each value a peer wrote that reading left out: a field, or `entry` for a whole item. */
export type RefuseValue = (field: string) => unknown;

/** Writes `items` into `map` where they differ; keys of vanished items are deleted. */
export function writeKeyed<T extends object>(
	map: KeyedStore,
	items: readonly T[],
	ids: PartIds,
	spec: PartSpec<T>,
	{ mint, keep, own, cells }: WriteOptions,
): void {
	const existing = new Map<string, unknown>();
	const position = new Map<string, number>();
	for (const [key, raw] of map.entries())
		if (isEntry(raw) && !keep?.has(key) && !ids.incomplete.has(key)) {
			existing.set(key, raw.d);
			position.set(key, raw.i);
		}
	const used = new Set<string>();
	const list = items.flatMap((item) => {
		const key = ids.pendingKey(item);
		if (key !== undefined) {
			used.add(key);
			if (
				map instanceof PlacedStore &&
				'anchor' in item &&
				!jsonEqual(ids.incomplete.get(key), item.anchor)
			) {
				map.move(key, item.anchor);
				ids.incomplete.set(key, structuredClone(item.anchor));
			}
			return [];
		}
		const encoded = spec.encode(item);
		return encoded === undefined ? [] : [{ item, encoded }];
	});
	const keys: (string | undefined)[] = list.map(() => undefined);
	/** Two people's "Picture 1" are two pictures. */
	const natural = (encoded: unknown): string | undefined =>
		own && isRecord(encoded) && 'anchor' in encoded ? undefined : naturalOf(spec, encoded);
	if (spec.fixedKey) {
		list.forEach(({ encoded }, n) => {
			const base = spec.fixedKey?.(encoded) ?? '';
			let key = base;
			for (let dup = 2; used.has(key); dup++) key = `${base}#${dup}`;
			used.add(key);
			keys[n] = key;
		});
	} else {
		list.forEach(({ item }, n) => {
			const key = ids.byItem.get(item);
			if (key !== undefined && existing.has(key) && !used.has(key)) {
				used.add(key);
				keys[n] = key;
			}
		});
		const exact = new Map<string, string[]>();
		const loose = new Map<string, string[]>();
		for (const [key, d] of existing) {
			if (used.has(key)) continue;
			push(exact, textOf(spec, d), key);
			const nat = natural(d);
			if (nat !== undefined) push(loose, nat, key);
		}
		const take = (index: Map<string, string[]>, at: string | undefined): string | undefined => {
			const found = at === undefined ? undefined : index.get(at);
			while (found?.length) {
				const key = found.shift();
				if (key !== undefined && !used.has(key)) return key;
			}
			return undefined;
		};
		for (const pass of ['exact', 'natural'] as const)
			list.forEach(({ encoded }, n) => {
				if (keys[n] !== undefined) return;
				const key =
					pass === 'exact' ? take(exact, textOf(spec, encoded)) : take(loose, natural(encoded));
				if (key !== undefined) {
					used.add(key);
					keys[n] = key;
				}
			});
		// An edit that replaced items (the model swaps the object) is the same entry updated in place:
		// pair what is left over in order when as many items as entries remain.
		const unmatched = list.flatMap((_entry, n) => (keys[n] === undefined ? [n] : []));
		const spare = [...existing.keys()]
			.filter((key) => !used.has(key))
			.sort((a, b) => (position.get(a) ?? 0) - (position.get(b) ?? 0) || (a < b ? -1 : 1));
		if (!own && unmatched.length > 0 && unmatched.length === spare.length)
			unmatched.forEach((n, k) => {
				const key = spare[k];
				if (key === undefined) return;
				used.add(key);
				keys[n] = key;
			});
		const copies = new Map<string, number>();
		const nextKey = (encoded: unknown): string => {
			if (!own) return mint();
			const base = ownKey(encoded, textOf(spec, encoded));
			const n = (copies.get(base) ?? 0) + 1;
			copies.set(base, n);
			return n > 1 ? `${base}.${n}` : base;
		};
		list.forEach(({ encoded }, n) => {
			if (keys[n] !== undefined) return;
			let key = nextKey(encoded);
			while (map.has(key) || used.has(key)) key = nextKey(encoded);
			used.add(key);
			keys[n] = key;
		});
	}
	const order = positions(keys, position);
	list.forEach(({ item, encoded }, n) => {
		const key = keys[n];
		if (key === undefined) return;
		ids.set(item, key);
		const d =
			spec.stamp?.(encoded, existing.get(key), item, {
				...map.clocks(),
				...cells,
			}) ?? encoded;
		map.setIfChanged(key, { i: order[n] ?? n, d });
	});
	if (own) return;
	for (const key of map.keys()) if (!used.has(key) && !keep?.has(key)) map.delete(key);
}

/**
 * The items of `map` in order, reusing the objects of `local` that still match; undefined when
 * unchanged. Items the room says nothing about stay, last: those it cannot carry and those in `own`.
 * With `unread` only the entries without an item here are read, and `local` stays as it is.
 */
export function readKeyed<T extends object>(
	map: KeyedStore,
	local: readonly T[],
	ids: PartIds,
	spec: PartSpec<T>,
	refuse?: RefuseValue,
	own?: ReadonlySet<unknown>,
	unread = false,
): T[] | undefined {
	const entries = [...map.entries()]
		.filter((pair): pair is [string, Entry] => isEntry(pair[1]))
		.filter(([key]) => !unread || !ids.byKey.has(key))
		.sort((a, b) => a[1].i - b[1].i || (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
	const held = new Set(entries.map(([key]) => ids.byKey.get(key)));
	const unclaimed = new Set<T>(local);
	const encodedOf = new Map<T, unknown>();
	const encode = (item: T): unknown => {
		if (!encodedOf.has(item)) encodedOf.set(item, spec.encode(item));
		return encodedOf.get(item);
	};
	let exact: Map<string, T[]> | undefined;
	let loose: Map<string, T[]> | undefined;
	const index = (): void => {
		if (exact) return;
		exact = new Map();
		loose = new Map();
		for (const item of local) {
			// One with an entry of its own is not another that looks the same.
			if (held.has(item) || (unread && ids.byItem.has(item))) continue;
			const encoded = encode(item);
			if (encoded === undefined) continue;
			push(exact, textOf(spec, encoded), item);
			// As in `writeKeyed`. One whose entry was just deleted is no other of the same name either.
			const isOther = own?.has(item) ? 'anchor' in item : spec.recall && ids.byItem.has(item);
			const nat = isOther ? undefined : naturalOf(spec, encoded);
			if (nat !== undefined) push(loose, nat, item);
		}
	};
	const claim = (found: T[] | undefined): T | undefined => {
		while (found?.length) {
			const item = found.shift();
			if (item !== undefined && unclaimed.has(item)) return item;
		}
		return undefined;
	};
	const next: T[] = [];
	const keep = new Map<string, T>();
	if (!unread) ids.incomplete.clear();
	const read = (key: string, entry: Entry): void => {
		let counterpart = ids.byKey.get(key) as T | undefined;
		if (counterpart && !unclaimed.has(counterpart)) counterpart = undefined;
		const former = spec.recall ? (ids.byKey.get(key) ?? ids.gone.get(key)) : undefined;
		// What it was here can be the item of an equal entry by now.
		const recalled =
			former && ids.byItem.get(former) === key ? (former as T | undefined) : undefined;
		const admitted = spec.admit?.(entry.d, counterpart ?? recalled);
		if (admitted !== undefined && admitted !== true) {
			refuse?.('entry');
			if (admitted !== false) {
				ids.incomplete.set(
					key,
					'anchor' in admitted ? structuredClone(admitted.anchor) : undefined,
				);
				if (counterpart) unclaimed.delete(counterpart);
				keep.set(key, admitted);
				next.push(admitted);
			}
			return;
		}
		if (!counterpart) {
			index();
			const nat = unread ? undefined : naturalOf(spec, entry.d);
			counterpart =
				claim(exact?.get(textOf(spec, entry.d))) ??
				claim(nat === undefined ? undefined : loose?.get(nat));
		}
		counterpart ??= spec.twin?.(entry.d);
		let item: T | undefined;
		if (
			counterpart &&
			(jsonEqual(encode(counterpart), entry.d) ||
				spec.follow?.(counterpart, encode(counterpart), entry.d))
		)
			item = counterpart;
		else {
			const localItem = counterpart ?? recalled;
			item = isJson(entry.d) ? spec.decode(entry.d, refuse, localItem) : undefined;
			if (!item) {
				refuse?.('entry');
				return;
			}
			spec.adopt?.(item, localItem);
		}
		if (counterpart) unclaimed.delete(counterpart);
		keep.set(key, item);
		next.push(item);
	};
	for (const [key, entry] of entries)
		try {
			read(key, entry);
		} catch {
			// What a check missed must not keep the rest of the workbook from being read.
			refuse?.('entry');
		}
	ids.overLimit = spec.overLimit === true || (unread && ids.overLimit);
	if (unread) {
		for (const [key, item] of keep) ids.set(item, key);
		const added = next.filter((item) => !local.includes(item));
		return added.length ? [...local, ...added] : undefined;
	}
	if (spec.recall) for (const [key, item] of ids.byKey) if (!keep.has(key)) ids.gone.set(key, item);
	ids.byKey.clear();
	for (const [key, item] of keep) ids.set(item, key);
	for (const item of local)
		if (unclaimed.has(item) && (own?.has(item) || encode(item) === undefined)) next.push(item);
	if (next.length === local.length && next.every((item, n) => item === local[n])) return undefined;
	return next;
}
