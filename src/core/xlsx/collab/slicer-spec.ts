// The slicers and timelines of a shared workbook: one entry of `xlsx:slicers` per frame, with the
// view, the anchor and what its cache filters, so inserting, moving, restyling, reconnecting and
// deleting one reaches everyone. What it selects is not here: that is the filter of its table or
// PivotTables, which each peer's own caches follow (`slicer/follow.ts`). A source is named by the
// key of its table's or PivotTable's entry, since names change and two tables added at once can
// take one id. Part names, unread markup, unique ids and scroll positions stay with their peer.
import type {
	DrawingObject,
	Slicer,
	SlicerBook,
	SlicerCache,
	SlicerFrameObject,
	Timeline,
	TimelineCache,
	Workbook,
	Worksheet,
} from '../model';
import { cloneBook } from '../slicer/book';
import { nextFrameId, slicerFrameXml } from '../slicer/frame-xml';
import { isDay } from '../slicer/follow';
import { boundsOfSpan, timelineSpan } from '../slicer/timeline-bounds';
import { type PartIds, type PrefixStore, push, type WriteOptions, writeKeyed } from './keyed';
import { numbering, numberName } from './numbering';
import { isRecord, jsonEqual } from './schema';
import { clone, isNum } from './setting-checks';
import {
	isSharedFrame,
	settings,
	type SharedCache,
	type SharedFrame,
	SLICER_CACHE,
} from './slicer-checks';
import { uniqueNames } from './slicer-names';
import { type Cache, SlicerSources, type Source, type View } from './slicer-sources';

/** More slicers and timelines than this in a workbook are left out of the room and refused from it. */
const MAX_FRAMES = 1024;

/** What the slicers need from the binding, for the sheet at an index of the workbook. */
export interface SlicerHost extends WriteOptions {
	/** The key of each sheet of the workbook; undefined for one the room does not have. */
	sheetKeys: readonly (string | undefined)[];
	store: (sheetKey: string) => PrefixStore;
	ids: (sheetKey: string, part: 'slicers' | 'tables' | 'pivots') => PartIds;
	refuse?: (field: string) => void;
}

const framesOf = (sheet: Worksheet): SlicerFrameObject[] =>
	sheet.drawings.filter(
		(d): d is SlicerFrameObject => d.kind === 'slicer' || d.kind === 'timeline',
	);

interface Entries {
	/** The entries this build reads, in order. */
	read: { key: string; i: number; raw: SharedFrame }[];
	/** The keys of the others: written by a later build, malformed or one too many. */
	unread: Set<string>;
}

/** The entries of one sheet, of which the first `max` can be read. */
function readEntries(store: PrefixStore, max: number): Entries {
	const read: Entries['read'] = [];
	const unread = new Set<string>();
	for (const [key, entry] of store.entries()) {
		const raw = isRecord(entry) && isNum(entry.i, -1e9) ? entry.d : undefined;
		if (isSharedFrame(raw)) read.push({ key, i: (entry as { i: number }).i, raw });
		else unread.add(key);
	}
	read.sort((a, b) => a.i - b.i || (a.key < b.key ? -1 : 1));
	for (const { key } of read.splice(max)) unread.add(key);
	return { read, unread };
}

/**
 * Writes the slicers and timelines of every sheet where they differ from the room's. An entry this
 * peer never drew, because it does not read it or its source is not here, is left as it is.
 */
export function writeSlicers(workbook: Workbook, host: SlicerHost): void {
	const sources = new SlicerSources(workbook, host);
	let entriesLeft = MAX_FRAMES;
	let framesLeft = MAX_FRAMES;
	workbook.sheets.forEach((sheet, index) => {
		const key = host.sheetKeys[index];
		if (key === undefined || sheet.carriedSheet) return;
		const { read, unread: keep } = readEntries(host.store(key), entriesLeft);
		entriesLeft -= read.length;
		const known = host.ids(key, 'slicers');
		for (const entry of read) if (known.read && !known.byKey.has(entry.key)) keep.add(entry.key);
		const frames = framesOf(sheet);
		for (const frame of frames.splice(framesLeft)) {
			const shared = known.byItem.get(frame);
			if (shared !== undefined) keep.add(shared);
		}
		framesLeft -= frames.length;
		writeKeyed(
			host.store(key),
			frames,
			known,
			{
				encode: (frame) => sources.encode(frame),
				decode: () => undefined,
				natural: (raw) => (isSharedFrame(raw) ? `${raw.kind}:${raw.name}` : undefined),
			},
			{ ...host, keep },
		);
	});
}

interface Item {
	sheet: number;
	/** The key of the entry; none for one of this peer that the room was not told of yet. */
	key?: string;
	raw: SharedFrame;
	source: Source;
	/** The frame drawn here for this entry, if any. */
	local?: SlicerFrameObject;
	name: string;
	cache: Cache;
}

/** Whether two caches filter by the same field of the same table or a common PivotTable. */
function sameCache(a: SharedCache, b: SharedCache): boolean {
	if (a.field !== b.field || a.table !== b.table) return false;
	const pivots = new Set(b.pivots);
	return a.table !== undefined || !!a.pivots?.some((ref) => pivots.has(ref));
}

/**
 * The entries of the room whose source is in the workbook, in the same order for every peer, and
 * then the slicers of this peer in `unsent`, which get another name where the room has theirs.
 * `full` when the room has no place for another one.
 */
function readRoom(
	workbook: Workbook,
	host: SlicerHost,
	sources: SlicerSources,
	unsent?: ReadonlySet<unknown>,
): { room: Item[]; full: boolean } {
	const items: Item[] = [];
	const own: Item[] = [];
	let left = MAX_FRAMES;
	workbook.sheets.forEach((sheet, index) => {
		const sheetKey = host.sheetKeys[index];
		if (sheetKey === undefined || sheet.carriedSheet) return;
		const { read: entries, unread } = readEntries(host.store(sheetKey), left);
		left -= entries.length;
		for (const _key of unread) host.refuse?.('entry');
		const frames = new Set<object>(framesOf(sheet));
		const named = new Map<string, SlicerFrameObject[]>();
		for (const frame of framesOf(sheet)) push(named, `${frame.kind}:${frame.name}`, frame);
		const { byKey } = host.ids(sheetKey, 'slicers');
		const known = new Map<string, SlicerFrameObject>();
		for (const { key } of entries) {
			const frame = byKey.get(key);
			if (frame && frames.delete(frame)) known.set(key, frame as SlicerFrameObject);
		}
		for (const { key, raw } of entries) {
			const source = sources.of(raw);
			if (!source) continue;
			const local =
				known.get(key) ??
				named.get(`${raw.kind}:${raw.name}`)?.find((frame) => {
					if (!frames.has(frame)) return false;
					const mine = sources.encode(frame);
					// One the room cannot carry is not the one of the room, unless it filters nothing.
					if (!mine) return !sources.isAlive(frame);
					return !unsent?.has(frame) || sameCache(mine.cache, raw.cache);
				});
			if (local) frames.delete(local);
			const item = { sheet: index, key, raw, source, name: raw.name };
			items.push({ ...item, ...(local && { local }) } as Item);
		}
		for (const local of framesOf(sheet)) {
			if (!frames.has(local) || !unsent?.has(local)) continue;
			const raw = sources.encode(local);
			const source = raw && sources.of(raw);
			if (source) own.push({ sheet: index, raw, source, local, name: raw.name } as Item);
		}
	});
	return { room: [...items, ...own], full: left === 0 };
}

/**
 * Slicers of this peer that stay though the room has no entry for them: their table or PivotTable is
 * not in the room, or the room is full. One with the name of a slicer or cache of the room gets
 * another name. Returns the sheets it changed.
 */
function stepAside(
	workbook: Workbook,
	sources: SlicerSources,
	room: ReadonlyMap<Item, string>,
	stays: (frame: SlicerFrameObject, sheet: number) => boolean,
	unsent?: Set<unknown>,
): Set<number> {
	const locals = new Set([...room.keys()].map(({ local }) => local));
	// A cache that a slicer of the room uses here too is the one the room names.
	const common = new Set(
		[...locals].map((frame) => (frame ? sources.modelOf(frame)?.cache : undefined)),
	);
	const names = new Set([...room.keys()].map(({ name }) => name.toLowerCase()));
	const cacheNames = new Set([...room.values()].map((name) => name.toLowerCase()));
	const touched = new Set<number>();
	const cacheClashes = (cache: Cache): boolean =>
		!common.has(cache) && cacheNames.has(cache.name.toLowerCase());
	const clashing = workbook.sheets.flatMap((sheet, index) =>
		framesOf(sheet).flatMap((frame) => {
			const model = locals.has(frame) ? undefined : sources.modelOf(frame);
			if (!model || !stays(frame, index)) return [];
			return names.has(frame.name.toLowerCase()) || cacheClashes(model.cache)
				? [{ sheet, index, frame, model }]
				: [];
		}),
	);
	if (!clashing.length) return touched;
	const book = cloneBook(workbook);
	book.dirty = true;
	const views: View[] = [...book.slicers, ...book.timelines];
	const caches: Cache[] = [...book.caches, ...book.timelineCaches];
	const lower = (list: readonly { name: string }[]) => list.map(({ name }) => name.toLowerCase());
	const rename = numbering(new Set([...names, ...lower(views)]), () => ' ');
	const renameCache = numbering(new Set([...cacheNames, ...lower(caches)]), numberName);
	const moved = new Map<Cache, string>();
	for (const { sheet, index, frame, model } of clashing) {
		const list: readonly View[] = frame.kind === 'slicer' ? book.slicers : book.timelines;
		const view = list.find(({ name }) => name === model.view.name)!;
		if (cacheClashes(model.cache)) {
			const known = moved.get(model.cache) ?? renameCache(model.cache.name);
			const of: readonly Cache[] = frame.kind === 'slicer' ? book.caches : book.timelineCaches;
			for (const cache of of) if (cache.name === model.cache.name) cache.name = known;
			moved.set(model.cache, known);
			view.cache = known;
		}
		touched.add(index);
		if (!names.has(frame.name.toLowerCase())) continue;
		view.name = rename(frame.name);
		const next = newFrame(frame.kind, view.name, nextFrameId(sheet.drawings), clone(frame.anchor));
		sheet.drawings = sheet.drawings.map((drawing) => (drawing === frame ? next : drawing));
		if (unsent?.delete(frame)) unsent.add(next);
	}
	workbook.slicers = book;
	return touched;
}

/** What only this peer's package knows of a cache or view it had before. */
const keptParts = (local: { uid?: string; partName?: string } | undefined) => ({
	...(local?.uid !== undefined && { uid: local.uid }),
	...(local?.partName !== undefined && { partName: local.partName }),
});

/** The cache of an entry; undefined for a timeline on a field without dates. */
function decodeCache(
	workbook: Workbook,
	{ raw, source }: Item,
	name: string,
	before: SlicerBook | undefined,
): Cache | undefined {
	const { field: sourceName, id } = raw.cache;
	const same = <T extends Cache>(list: readonly T[] | undefined): T | undefined =>
		list?.find((entry) => entry.name === name && entry.sourceName === sourceName);
	if ('table' in source) {
		const found = same(before?.caches);
		const local = found?.source.kind === 'table' ? found : undefined;
		return {
			...keptParts(local),
			...(local?.sourceXml !== undefined && { sourceXml: local.sourceXml }),
			...settings(raw.cache, SLICER_CACHE),
			name,
			sourceName,
			source: { kind: 'table', tableId: source.table.id, column: source.column },
		};
	}
	const pivots = source.targets.map(({ sheet, pivot }) => ({
		tabId: sheet.sheetId,
		name: pivot.name,
	}));
	const pivotCacheId = id!;
	if (raw.kind === 'slicer') {
		const found = same(before?.caches);
		const local = found?.source.kind === 'pivot' ? found : undefined;
		return {
			...keptParts(local),
			...(local?.sourceXml !== undefined && { sourceXml: local.sourceXml }),
			...settings(raw.cache, SLICER_CACHE),
			name,
			sourceName,
			source: { kind: 'pivot', pivotCacheId, pivots },
		};
	}
	const local = same(before?.timelineCaches);
	if (local) return { ...local, pivotCacheId, pivots };
	const { date1904 } = workbook;
	const span = timelineSpan(source.targets[0]!.pivot, sourceName);
	if (!span?.every((serial) => isDay(Math.floor(serial), date1904))) return undefined;
	return {
		name,
		sourceName,
		pivotCacheId,
		pivots,
		// The range follows from the filters of the reports (`followSharedReports`).
		bounds: boundsOfSpan(span, date1904),
		filterType: 'unknown',
		minimalRefreshVersion: 6,
		lastRefreshVersion: 6,
	};
}

function decodeView(item: Item, sources: SlicerSources): View {
	const { raw, local: frame, cache, name, sheet } = item;
	const local = frame && sources.modelOf(frame)?.view;
	const own = {
		...keptParts(local),
		...(local?.extLstXml !== undefined && { extLstXml: local.extLstXml }),
		...clone(raw.view),
		name,
		cache: cache.name,
		sheet,
	};
	if (raw.kind === 'slicer') {
		const start = local && 'startItem' in local ? local.startItem : undefined;
		return { ...own, ...(start !== undefined && { startItem: start }) } as Slicer;
	}
	const level = (raw.view.level as number | undefined) ?? 2;
	const was = local as Timeline | undefined;
	const scrollPosition =
		was && was.level === level ? was.scrollPosition : (cache as TimelineCache).bounds.start;
	return {
		...own,
		level,
		selectionLevel: (raw.view.selectionLevel as number | undefined) ?? level,
		...(scrollPosition !== undefined && { scrollPosition }),
	} as Timeline;
}

/** `next` with what `before` had too in the order it had there. */
function inOrder<T extends { name: string }>(next: T[], before: readonly T[] | undefined): T[] {
	const at = new Map(before?.map((entry, i) => [entry.name, i]));
	return next
		.map((entry, i) => ({ entry, i: at.get(entry.name) ?? (before?.length ?? 0) + i }))
		.sort((a, b) => a.i - b.i)
		.map(({ entry }) => entry);
}

/** The frame of an entry: the one drawn here while it is the same. */
function decodeFrame({ raw, local, name }: Item, nextId: () => number): SlicerFrameObject {
	const anchor = clone(raw.anchor);
	if (local?.name === name)
		return jsonEqual(clone(local.anchor), anchor) ? local : { ...local, anchor };
	return newFrame(raw.kind, name, nextId(), anchor);
}

function newFrame(
	kind: SlicerFrameObject['kind'],
	name: string,
	id: number,
	anchor: SlicerFrameObject['anchor'],
): SlicerFrameObject {
	const box = { x: 0, y: 0, cx: 0, cy: 0 };
	return { kind, anchor, name, sourceXml: slicerFrameXml(kind, name, id, anchor, box) };
}

/**
 * Reads the slicers and timelines of the room into the workbook. Ones the room cannot carry (their
 * PivotTable is not shared, or it is full), the placeholders of a file and those in `unsent` stay.
 * Returns the sheets that changed.
 */
export function applySlicers(
	workbook: Workbook,
	host: SlicerHost,
	unsent?: Set<unknown>,
): Set<number> {
	const items: Item[] = [];
	let sources = new SlicerSources(workbook, host);
	const { room, full } = readRoom(workbook, host, sources, unsent);
	const cacheNames = uniqueNames(room);
	/** Whether the room says nothing about a slicer of this peer, which is not one of its own then. */
	const stays = (frame: SlicerFrameObject, sheet: number): boolean => {
		const sheetKey = host.sheetKeys[sheet];
		return (
			!!unsent?.has(frame) ||
			(full && (sheetKey === undefined || !host.ids(sheetKey, 'slicers').byItem.has(frame))) ||
			(sources.isAlive(frame) && (sheetKey === undefined || !sources.encode(frame)))
		);
	};
	const touched = stepAside(workbook, sources, cacheNames, stays, unsent);
	if (touched.size) sources = new SlicerSources(workbook, host);
	const before = workbook.slicers;
	const caches = new Map<string, Cache>();
	for (const item of room) {
		const name = cacheNames.get(item)!;
		const cache = caches.get(name) ?? decodeCache(workbook, item, name, before);
		if (!cache) continue;
		caches.set(name, cache);
		items.push({ ...item, cache });
	}
	const views = new Map(items.map((item) => [item, decodeView(item, sources)]));
	const names = new Set(items.map((item) => `${item.raw.kind}:${item.name}`));
	/** The views of this peer that stay: nothing in the room is about them. */
	const own = new Set<View>([...(before?.slicers ?? []), ...(before?.timelines ?? [])]);
	const bySheet = new Map<number, Item[]>();
	for (const item of items) push(bySheet, item.sheet, item);
	workbook.sheets.forEach((sheet, index) => {
		const sheetKey = host.sheetKeys[index];
		const here = bySheet.get(index) ?? [];
		const known = sheetKey === undefined ? undefined : host.ids(sheetKey, 'slicers');
		known?.byKey.clear();
		if (known) known.read = true;
		if (!here.length && !framesOf(sheet).length) return;
		const replaced = new Map(
			here.flatMap((item) => (item.local ? [[item.local as object, item] as const] : [])),
		);
		const placed: { frame: SlicerFrameObject; key: string | undefined }[] = [];
		let lastId: number | undefined;
		const nextId = (): number =>
			(lastId = lastId === undefined ? nextFrameId(sheet.drawings) : lastId + 1);
		const place = (item: Item): SlicerFrameObject => {
			const { key } = item;
			const frame = decodeFrame(item, nextId);
			if (frame !== item.local) touched.add(index);
			if (key === undefined) unsent?.add(frame);
			placed.push({ frame, key });
			return frame;
		};
		const next = sheet.drawings.flatMap((drawing): DrawingObject[] => {
			if (drawing.kind !== 'slicer' && drawing.kind !== 'timeline') return [drawing];
			const item = replaced.get(drawing);
			const model = sources.modelOf(drawing);
			if (model && item) own.delete(model.view);
			if (item) return [place(item)];
			if (!model || (!names.has(`${drawing.kind}:${drawing.name}`) && stays(drawing, index)))
				return [drawing];
			own.delete(model.view);
			touched.add(index);
			return [];
		});
		for (const item of here) if (!item.local) next.push(place(item));
		if (touched.has(index)) sheet.drawings.splice(0, sheet.drawings.length, ...next);
		for (const { frame, key } of placed) if (key !== undefined) known?.set(frame, key);
	});

	const book: SlicerBook = {
		...(before?.dirty !== undefined && { dirty: before.dirty }),
		...(before?.removedParts && { removedParts: before.removedParts }),
		caches: [],
		slicers: [],
		timelineCaches: [],
		timelines: [],
	};
	const used = (list: readonly View[]) => new Set(list.map((view) => view.cache));
	const kept = <T extends View>(kind: SharedFrame['kind'], list: readonly T[] | undefined) =>
		(list ?? []).filter((view) => own.has(view) && !names.has(`${kind}:${view.name}`));
	const shared = (kind: SharedFrame['kind']) =>
		items.filter(({ raw }) => raw.kind === kind).map((item) => views.get(item)!);
	const roomCaches = [...caches.values()];
	const together = <T extends Cache>(
		list: readonly T[] | undefined,
		own: T[],
		names: Set<string>,
	) =>
		inOrder(
			[...own, ...(list ?? []).filter((c) => names.has(c.name) && !caches.has(c.name))],
			list,
		);
	book.slicers = inOrder(
		[...kept('slicer', before?.slicers), ...(shared('slicer') as Slicer[])],
		before?.slicers,
	);
	book.timelines = inOrder(
		[...kept('timeline', before?.timelines), ...(shared('timeline') as Timeline[])],
		before?.timelines,
	);
	book.caches = together(
		before?.caches,
		roomCaches.filter((cache): cache is SlicerCache => 'source' in cache),
		used(book.slicers),
	);
	book.timelineCaches = together(
		before?.timelineCaches,
		roomCaches.filter((cache): cache is TimelineCache => !('source' in cache)),
		used(book.timelines),
	);
	if (before ? jsonEqual(before, book) : !items.length) return touched;
	book.dirty = true;
	const partsOf = (of: SlicerBook | undefined) =>
		new Set(
			[of?.caches, of?.slicers, of?.timelineCaches, of?.timelines].flatMap((list) =>
				(list ?? []).flatMap((entry) => entry.partName ?? []),
			),
		);
	const live = partsOf(book);
	const removed = [...new Set([...(before?.removedParts ?? []), ...partsOf(before)])].filter(
		(part) => !live.has(part),
	);
	if (removed.length) book.removedParts = removed;
	else delete book.removedParts;
	workbook.slicers = book;
	for (const { sheet } of items) touched.add(sheet);
	return touched;
}
