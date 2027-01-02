/**
 * collaboration-layouts-store.ts: what a room says about its layouts, and which of them this page's
 * file has (`collaboration-layouts.ts`).
 */
import type { ElementCopySource } from '../../core/carried/copy-source';
import { MAX_HEADER_LENGTH } from '../../core/carried/format';
import { type LayoutIds, MAX_LAYOUT_LENGTH } from '../../core/carried/layout-chain';
import { isPartDigest } from '../../core/carried/part-manifest';
import type { AddLayout } from '../../core/utils/shared-model';
import { DESCRIBED, isNewLayoutName, type LayoutEntry } from './collaboration-layouts';
import type { OwnLayouts } from './collaboration-own-layouts';
import type { RoomParts } from './collaboration-parts';
import { MAX_BUNDLE_BYTES, unpackPart } from './collaboration-parts-store';

export const CONTENT = 'c:';

const MAX_ENTRY_LENGTH = 4096;
/** How many forms of a layout its description tells of. */
export const MAX_IDS = 8;
/** More layouts than this are on no slides of a real deck. */
const MAX_DESCRIBED = 400;
/** How many descriptions a page remembers, and how many a room keeps of layouts no slide is on. */
const MAX_TOLD = 500;
const MAX_UNUSED = 32;
/**
 * The most characters of layouts one open deck takes from its rooms, pictures included: a few bytes
 * can unpack to a large one, and a room can hold any number of them, one after the other.
 */
export const MAX_UNPACKED = 64 * 1024 * 1024;

export function readEntry(text: unknown): LayoutEntry | undefined {
	if (typeof text !== 'string' || text.length > MAX_ENTRY_LENGTH) return undefined;
	try {
		const { v, f, n, d, ids } = JSON.parse(text) as Record<string, unknown>;
		if (v !== 1 || !Array.isArray(ids) || ids.length === 0 || ids.length > MAX_IDS)
			return undefined;
		const read = (ids as unknown[]).map((pair): LayoutIds | undefined => {
			const [layout, master] = Array.isArray(pair) ? (pair as unknown[]) : [];
			return isPartDigest(layout) && (master === '' || isPartDigest(master))
				? { layout, master }
				: undefined;
		});
		if (!read.every((pair) => pair !== undefined)) return undefined;
		return {
			text,
			ids: read as LayoutIds[],
			...(typeof f === 'string' && { file: f }),
			...(typeof n === 'string' && { name: n }),
			...(typeof d === 'string' && { made: d }),
		};
	} catch {
		return undefined;
	}
}

export function newEntry({ file, name, made, ids }: Omit<LayoutEntry, 'text'>): LayoutEntry {
	const text = JSON.stringify({
		v: 1,
		...(file !== undefined && file.length <= 256 && { f: file }),
		...(name && name.length <= 256 && { n: name }),
		...(made !== undefined && { d: made }),
		ids: ids.map(({ layout, master }) => [layout, master]),
	});
	return { text, file, name, made, ids };
}

/** The layouts slides of the room are on, each with the files these slides are from. */
export function layoutsInUse({ layouts, slides }: RoomParts): Map<string, Set<string | undefined>> {
	const paths = new Map<string, Set<string | undefined>>();
	for (const { id, packageFingerprint } of slides) {
		const path = layouts.used.get(id);
		if (path === undefined) continue;
		if (!paths.has(path) && paths.size >= MAX_DESCRIBED) break;
		paths.set(path, (paths.get(path) ?? new Set()).add(packageFingerprint));
	}
	return paths;
}

/** Take in what the room says about the layouts of its slides. */
export function readLayoutEntries(room: RoomParts): void {
	const { described, local, brought, told } = room.layouts;
	const before = new Map(described);
	described.clear();
	const inUse = layoutsInUse(room);
	// A layout that is on no slide now can be on one again, after Undo.
	for (const path of new Set([...inUse.keys(), ...local.keys()])) {
		const text = room.map().get(DESCRIBED + path) ?? told.get(path);
		const known = before.get(path);
		const entry = known?.text === text ? known : readEntry(text);
		const files = inUse.get(path);
		// A client of an earlier release can have opened another file here, without a word about this.
		const isOfSlides =
			entry?.file === undefined || !files || files.has(entry.file) || files.has(undefined);
		if (entry && isOfSlides) {
			described.set(path, entry);
			if (isNewLayoutName(path) && (told.has(path) || told.size < MAX_TOLD))
				told.set(path, entry.text);
		} else if (!brought.has(path)) local.delete(path);
	}
}

/**
 * Put back what the room forgot of layouts that slides are on again, and forget some of those no
 * slide is on. Whoever can bring a slide back, by Undo, has seen what was said of its layout.
 */
export function tidyLayoutEntries(
	{ map, slideMaps, layouts }: RoomParts,
	write: (change: () => void) => void,
): void {
	const inUse = new Set(slideMaps().map((slide) => slide.get('layoutPath')));
	const unused: string[] = [];
	map().forEach((_value, key) => {
		const path = key.slice(DESCRIBED.length);
		if (key.startsWith(DESCRIBED) && isNewLayoutName(path) && !inUse.has(path)) unused.push(key);
	});
	const isLost = ([path]: [string, string]): boolean =>
		inUse.has(path) && map().get(DESCRIBED + path) === undefined;
	const lost = [...layouts.told].filter(isLost);
	const old = unused.slice(0, -MAX_UNUSED);
	if (lost.length + old.length === 0) return;
	write(() => {
		for (const [path, text] of lost) map().set(DESCRIBED + path, text);
		for (const key of old) map().delete(key);
	});
}

/** The layout in this page's file that the room describes as `entry`, under any name. */
async function findHere(
	own: OwnLayouts,
	path: string,
	{ ids, name }: LayoutEntry,
	before: string | undefined,
): Promise<string | undefined> {
	for (const part of [before, path])
		if (part !== undefined && own.has(part) && (await own.isOneOf(part, ids))) return part;
	for (const [part, known] of own.source.deck.layouts)
		if (own.has(part) && ids.some(({ layout }) => known.has(layout))) return part;
	for (const part of own.parts())
		if ((name === undefined || (await own.nameOf(part)) === name) && (await own.isOneOf(part, ids)))
			return part;
	return undefined;
}

/** Entries that are not what they were sent as. */
const wrong = new WeakSet<Uint8Array>();

export function noteWrong(room: RoomParts, id: string): void {
	const entry = room.map().get(CONTENT + id);
	if (entry instanceof Uint8Array) wrong.add(entry);
}

/** Whether the room has the layout or master `id`, as far as is known. */
export function isContentThere(room: RoomParts, id: string): boolean {
	const entry = room.map().get(CONTENT + id);
	return entry instanceof Uint8Array && entry.length <= MAX_BUNDLE_BYTES && !wrong.has(entry);
}

export const mayUnpack = ({ deck }: ElementCopySource): boolean =>
	deck.unpacked.length < MAX_UNPACKED;

function contentOf(room: RoomParts, source: ElementCopySource, id: string): string | undefined {
	if (!isContentThere(room, id)) return undefined;
	const entry = room.map().get(CONTENT + id) as Uint8Array;
	const { unpacked } = source.deck;
	const isKnown = unpacked.entries.has(entry);
	const most = Math.min(
		MAX_LAYOUT_LENGTH + MAX_HEADER_LENGTH,
		isKnown ? Infinity : MAX_UNPACKED - unpacked.length,
	);
	const text = most > 0 ? unpackPart(entry, most) : undefined;
	if (!isKnown) {
		unpacked.entries.add(entry);
		// To find that it is too large took as much.
		unpacked.length += text?.length ?? most;
	}
	if (text === undefined) wrong.add(entry);
	return text;
}

/** The texts of `ids` in the room; of the master an empty one when the file has it. */
async function textsInRoom(
	room: RoomParts,
	own: OwnLayouts,
	ids: LayoutIds,
	masters: Map<string, string | undefined>,
) {
	if (!isContentThere(room, ids.layout)) return undefined;
	const hasMaster = await own.hasMaster(ids.master);
	if (!hasMaster && !isContentThere(room, ids.master)) return undefined;
	const layoutText = contentOf(room, own.source, ids.layout);
	if (!hasMaster && !masters.has(ids.master))
		masters.set(ids.master, contentOf(room, own.source, ids.master));
	const masterText = hasMaster ? '' : masters.get(ids.master);
	return layoutText && masterText !== undefined ? { ...ids, layoutText, masterText } : undefined;
}

/** Puts layouts from the room into this page's file. */
export interface LayoutTaker {
	/** May give nothing now and put it there later. */
	readonly add: AddLayout;
	/** Whether `part` came into the file after it was last looked at. */
	readonly isAdded: (part: string) => boolean;
	/** Whether there is no use in trying the layout with this id now. */
	readonly isBusy: (id: string) => boolean;
}

/**
 * Find the layouts the room describes in this page's file, and put those into it that the room has
 * the content of.
 */
export async function resolveLayouts(
	room: RoomParts,
	own: OwnLayouts,
	{ add, isAdded, isBusy }: LayoutTaker,
): Promise<void> {
	const { described, local, missing, brought } = room.layouts;
	const inUse = layoutsInUse(room);
	const masters = new Map<string, string | undefined>();
	for (const [path, entry] of [...described]) {
		const before = local.get(path);
		if (isAdded(before ?? '') || brought.has(path)) continue;
		// A save put it there since this state of the file was read.
		const since = before !== undefined && !own.has(before) && own.source.deck.layouts.get(before);
		if (since && entry.ids.some(({ layout }) => since.has(layout))) continue;
		let here = await findHere(own, path, entry, before);
		for (const ids of here === undefined && inUse.has(path) ? [...entry.ids].reverse() : []) {
			if (here !== undefined || ids.master === '' || isBusy(ids.layout)) continue;
			const texts = await textsInRoom(room, own, ids, masters);
			here = texts && (await add(texts));
		}
		if (described.get(path) !== entry) continue;
		if (here === undefined) {
			local.delete(path);
			continue;
		}
		local.set(path, here);
		missing.delete(path);
		// Forms of it can go from the description later, this one stays.
		own.remember(here, entry.ids[0]!.layout);
	}
}
