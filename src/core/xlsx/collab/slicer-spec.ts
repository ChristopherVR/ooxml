// The slicers and timelines of a shared workbook: one entry of `xlsx:slicers` per frame, with the
// view, the anchor and what its cache filters, so inserting, moving, restyling, reconnecting and
// deleting one reaches everyone. What it selects is not here: that is the filter of its table or
// PivotTables, which each peer's own caches follow (`slicer/follow.ts`). A source is named by the
// key of its table's or PivotTable's entry, since names change and two tables added at once can
// take one id. Part names, unread markup, unique ids and scroll positions stay with their peer.
import type {
	DrawingAnchor,
	DrawingObject,
	PivotTable,
	Slicer,
	SlicerBook,
	SlicerCache,
	SlicerFrameObject,
	Table,
	Timeline,
	TimelineCache,
	Workbook,
	Worksheet,
} from '../model';
import { nextFrameId, slicerFrameXml } from '../slicer/frame';
import { isDay } from '../slicer/follow';
import { slicerPivotTargets } from '../slicer/targets';
import { boundsOfSpan, timelineSpan } from '../slicer/timeline-bounds';
import { type PartIds, type PrefixStore, type WriteOptions, writeKeyed } from './keyed';
import { isText } from './part-specs';
import { isRecord, jsonEqual } from './schema';
import { clone, every, isBool, isInt, isNum, optional } from './setting-checks';

/** More frames than this on one sheet are left out of the room and refused from it. */
const MAX_FRAMES = 4096;
const MAX_REPORTS = 1024;

/** What the slicers need from the binding, for the sheet at an index of the workbook. */
export interface SlicerHost extends WriteOptions {
	/** The key of each sheet of the workbook; undefined for one the room does not have. */
	sheetKeys: readonly (string | undefined)[];
	store: (sheetKey: string) => PrefixStore;
	ids: (sheetKey: string, part: 'slicers' | 'tables' | 'pivots') => PartIds;
	refuse?: (field: string) => void;
}

type View = Slicer | Timeline;
type Cache = SlicerCache | TimelineCache;

interface SharedCache {
	name: string;
	field: string;
	/** `${sheet key}/${table key}` and the id of the column. */
	table?: string;
	column?: number;
	/** The PivotTables, as `${sheet key}/${PivotTable key}`, and the identity of their cache. */
	pivots?: string[];
	id?: number;
	[setting: string]: unknown;
}
interface SharedFrame {
	kind: SlicerFrameObject['kind'];
	name: string;
	anchor: DrawingAnchor;
	view: Record<string, unknown>;
	cache: SharedCache;
}

type Checks = Record<string, (value: unknown) => boolean>;
/** Text an XML attribute can hold. */
const isLabel = (v: unknown, max = 255): v is string =>
	isText(v, max) && !/\p{Cc}/u.test(v.replace(/[\t\n\r]/g, ''));
const isName = (v: unknown): v is string => isLabel(v) && v.trim() !== '';
const oneOf = (...values: string[]) => {
	return (v: unknown): boolean => typeof v === 'string' && values.includes(v);
};

const SLICER_VIEW: Checks = {
	caption: isLabel,
	style: isLabel,
	columnCount: (v) => isInt(v, 20_000) && v >= 1,
	rowHeight: (v) => isNum(v, 1, 9_144_000),
	showCaption: isBool,
	lockedPosition: isBool,
	level: (v) => isInt(v, 65_535),
};
const TIMELINE_VIEW: Checks = {
	caption: isLabel,
	style: isLabel,
	showHeader: isBool,
	showSelectionLabel: isBool,
	showTimeLevel: isBool,
	showHorizontalScrollbar: isBool,
	level: (v) => isInt(v, 3),
	selectionLevel: (v) => isInt(v, 3),
};
const SLICER_CACHE: Checks = {
	sortOrder: oneOf('ascending', 'descending'),
	customListSort: isBool,
	showMissing: isBool,
	hideNoData: isBool,
	crossFilter: oneOf('showItemsWithDataAtTop', 'showItemsWithNoData', 'none'),
};

const viewChecks = (kind: SharedFrame['kind']): Checks =>
	kind === 'slicer' ? SLICER_VIEW : TIMELINE_VIEW;

/** The settings `checks` names, of a view or cache. */
function settings(source: object, checks: Checks): Record<string, unknown> {
	const from = source as Record<string, unknown>;
	const out: Record<string, unknown> = {};
	for (const key of Object.keys(checks)) if (from[key] !== undefined) out[key] = from[key];
	return out;
}

const pass = (raw: Record<string, unknown>, checks: Checks, known: readonly string[] = []) =>
	Object.entries(raw).every(
		([key, value]) => known.includes(key) || (Object.hasOwn(checks, key) && checks[key]?.(value)),
	);

const MAX_OFFSET = 1e9;
const isMarker = (raw: unknown): boolean =>
	isRecord(raw) &&
	isInt(raw.row, 1_048_575) &&
	isInt(raw.col, 16_383) &&
	isNum(raw.colOffset, -MAX_OFFSET, MAX_OFFSET) &&
	isNum(raw.rowOffset, -MAX_OFFSET, MAX_OFFSET);
const isAnchor = (raw: unknown): raw is DrawingAnchor =>
	isRecord(raw) &&
	isMarker(raw.from) &&
	optional(raw.to, isMarker) &&
	optional(raw.ext, (v) => isRecord(v) && isNum(v.cx) && isNum(v.cy));

const isRef = (v: unknown): v is string => isText(v, 256) && v.indexOf('/') > 0;

function isSharedFrame(raw: unknown): raw is SharedFrame {
	if (!isRecord(raw) || (raw.kind !== 'slicer' && raw.kind !== 'timeline')) return false;
	const { kind, view, cache } = raw;
	if (!isName(raw.name) || !isAnchor(raw.anchor) || !isRecord(view) || !isRecord(cache))
		return false;
	if (!pass(view, viewChecks(kind))) return false;
	// The cache name is also a defined name of the workbook.
	if (!isText(cache.name, 255) || !/^[\p{L}_][\p{L}\p{M}\p{N}_.\\?]*$/u.test(cache.name))
		return false;
	if (!isLabel(cache.field, 1024)) return false;
	const known = ['name', 'field', 'table', 'column', 'pivots', 'id'];
	if (!pass(cache, kind === 'slicer' ? SLICER_CACHE : {}, known)) return false;
	if (cache.table !== undefined)
		return (
			kind === 'slicer' &&
			isRef(cache.table) &&
			isInt(cache.column, 2 ** 31) &&
			cache.pivots === undefined
		);
	return (
		every(cache.pivots, MAX_REPORTS, isRef) &&
		(cache.pivots as unknown[]).length > 0 &&
		isInt(cache.id, 2 ** 32 - 1)
	);
}

/** The table a cache filters, with the index of its sheet. */
function tableOf(workbook: Workbook, id: number): [Table, number] | undefined {
	for (const [index, sheet] of workbook.sheets.entries()) {
		const table = sheet.tables.find((entry) => entry.id === id);
		if (table) return [table, index];
	}
	return undefined;
}

/** Whether the table, or one of the PivotTables, a cache filters is still there. */
const hasSource = (workbook: Workbook, cache: Cache): boolean =>
	'source' in cache && cache.source.kind === 'table'
		? !!tableOf(workbook, cache.source.tableId)
		: slicerPivotTargets(workbook, cache).length > 0;

function encodeCache(workbook: Workbook, cache: Cache, host: SlicerHost): SharedCache | undefined {
	const refOf = (index: number, part: 'tables' | 'pivots', item: object): string | undefined => {
		const sheet = host.sheetKeys[index];
		const key = sheet === undefined ? undefined : host.ids(sheet, part).byItem.get(item);
		return key === undefined ? undefined : `${sheet}/${key}`;
	};
	const base = { name: cache.name, field: cache.sourceName };
	if ('source' in cache && cache.source.kind === 'table') {
		const found = tableOf(workbook, cache.source.tableId);
		const table = found && refOf(found[1], 'tables', found[0]);
		if (table === undefined) return undefined;
		return { ...base, table, column: cache.source.column, ...settings(cache, SLICER_CACHE) };
	}
	// A report the room does not carry keeps its slicers and timelines on this peer too.
	const pivots = slicerPivotTargets(workbook, cache).map(({ sheetIndex, pivot }) =>
		refOf(sheetIndex, 'pivots', pivot),
	);
	if (!pivots.length || pivots.includes(undefined)) return undefined;
	const id =
		'source' in cache
			? cache.source.kind === 'pivot' && cache.source.pivotCacheId
			: cache.pivotCacheId;
	return {
		...base,
		pivots: pivots as string[],
		id: id as number,
		...('source' in cache && settings(cache, SLICER_CACHE)),
	};
}

const viewsOf = (book: SlicerBook, kind: SharedFrame['kind']): readonly View[] =>
	kind === 'slicer' ? book.slicers : book.timelines;
const cachesOf = (book: SlicerBook, kind: SharedFrame['kind']): readonly Cache[] =>
	kind === 'slicer' ? book.caches : book.timelineCaches;

/** The view and cache a frame draws; undefined for a placeholder of a file. */
function modelOf(book: SlicerBook | undefined, frame: SlicerFrameObject) {
	const view = book && viewsOf(book, frame.kind).find((entry) => entry.name === frame.name);
	const cache = view && cachesOf(book, frame.kind).find((entry) => entry.name === view.cache);
	return cache && { view, cache };
}

function encodeFrame(
	workbook: Workbook,
	frame: SlicerFrameObject,
	host: SlicerHost,
): SharedFrame | undefined {
	const model = modelOf(workbook.slicers, frame);
	const cache = model && encodeCache(workbook, model.cache, host);
	if (!cache) return undefined;
	const { kind, name, anchor } = frame;
	const out = clone({ kind, name, anchor, view: settings(model.view, viewChecks(kind)), cache });
	return isSharedFrame(out) ? out : undefined;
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

function readEntries(store: PrefixStore): Entries {
	const read: Entries['read'] = [];
	const unread = new Set<string>();
	for (const [key, entry] of store.entries()) {
		const raw = isRecord(entry) && isNum(entry.i, -1e9) ? entry.d : undefined;
		if (isSharedFrame(raw)) read.push({ key, i: (entry as { i: number }).i, raw });
		else unread.add(key);
	}
	read.sort((a, b) => a.i - b.i || (a.key < b.key ? -1 : 1));
	for (const { key } of read.splice(MAX_FRAMES)) unread.add(key);
	return { read, unread };
}

/**
 * Writes the slicers and timelines of every sheet where they differ from the room's. An entry this
 * peer never drew, because it does not read it or its source is not here, is left as it is.
 */
export function writeSlicers(workbook: Workbook, host: SlicerHost): void {
	workbook.sheets.forEach((sheet, index) => {
		const key = host.sheetKeys[index];
		if (key === undefined || sheet.carriedSheet) return;
		const { read, unread: keep } = readEntries(host.store(key));
		const known = host.ids(key, 'slicers');
		for (const entry of read) if (known.read && !known.byKey.has(entry.key)) keep.add(entry.key);
		const frames = framesOf(sheet).slice(0, MAX_FRAMES);
		const encoded = new Map(frames.map((frame) => [frame, encodeFrame(workbook, frame, host)]));
		writeKeyed(
			host.store(key),
			frames,
			host.ids(key, 'slicers'),
			{
				encode: (frame) => encoded.get(frame),
				decode: () => undefined,
				natural: (raw) => (isSharedFrame(raw) ? `${raw.kind}:${raw.name}` : undefined),
			},
			{ ...host, keep },
		);
	});
}

type Source =
	| { table: Table; column: number }
	| { targets: { sheet: Worksheet; pivot: PivotTable }[] };

/** What an entry's cache filters here, or undefined when none of it is in the workbook. */
function sourceOf(
	workbook: Workbook,
	{ kind, cache }: SharedFrame,
	host: SlicerHost,
): Source | undefined {
	const at = (ref: string, part: 'tables' | 'pivots') => {
		const cut = ref.indexOf('/');
		const key = ref.slice(0, cut);
		const index = host.sheetKeys.indexOf(key);
		const sheet = workbook.sheets[index];
		return sheet && { sheet, item: host.ids(key, part).byKey.get(ref.slice(cut + 1)) };
	};
	if (cache.table !== undefined) {
		const found = at(cache.table, 'tables');
		const table = found?.sheet.tables.find((entry) => entry === found.item);
		if (!table?.headerRow || table.filterNotModeled) return undefined;
		if (!table.columns.some((entry) => entry.sourceId === cache.column)) {
			// Another edit of the table won over the one that numbered its columns for this slicer.
			const column = table.columns.find((entry) => entry.name === cache.field);
			if (!column || column.sourceId !== undefined) return undefined;
			let next = Math.max(0, ...table.columns.map((entry) => entry.sourceId ?? 0)) + 1;
			for (const entry of table.columns) entry.sourceId ??= next++;
			return { table, column: column.sourceId! };
		}
		return { table, column: cache.column! };
	}
	const targets = new Map<PivotTable, { sheet: Worksheet; pivot: PivotTable }>();
	for (const ref of cache.pivots ?? []) {
		const found = at(ref, 'pivots');
		const pivot = found?.sheet.pivotTables?.find((entry) => entry === found.item);
		if (
			found &&
			pivot?.fields.includes(cache.field) &&
			pivot.pageFilter?.field !== cache.field &&
			(kind === 'slicer' || pivot.dateFields?.includes(cache.field))
		)
			targets.set(pivot, { sheet: found.sheet, pivot });
	}
	return targets.size ? { targets: [...targets.values()] } : undefined;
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
const sameCache = (a: SharedCache, b: SharedCache): boolean =>
	a.field === b.field &&
	(a.table === undefined
		? !!a.pivots?.some((ref) => b.pivots?.includes(ref))
		: a.table === b.table);

/**
 * The entries of the room whose source is in the workbook, in the same order for every peer, and
 * then the slicers of this peer in `unsent`, which get another name where the room has theirs.
 */
function readRoom(workbook: Workbook, host: SlicerHost, unsent?: ReadonlySet<unknown>): Item[] {
	const items: Item[] = [];
	const own: Item[] = [];
	workbook.sheets.forEach((sheet, index) => {
		const sheetKey = host.sheetKeys[index];
		if (sheetKey === undefined || sheet.carriedSheet) return;
		const { read: entries, unread } = readEntries(host.store(sheetKey));
		for (const _key of unread) host.refuse?.('entry');
		const frames = framesOf(sheet);
		const { byKey } = host.ids(sheetKey, 'slicers');
		const claimed = new Set<object>();
		const claim = (found: SlicerFrameObject | undefined) => found && claimed.add(found) && found;
		const known = new Map(
			entries.map(({ key }) => [key, claim(frames.find((frame) => frame === byKey.get(key)))]),
		);
		for (const { key, raw } of entries) {
			const source = sourceOf(workbook, raw, host);
			if (!source) continue;
			const local =
				known.get(key) ??
				claim(
					frames.find((f) => {
						if (claimed.has(f) || f.kind !== raw.kind || f.name !== raw.name) return false;
						const mine = unsent?.has(f) && encodeFrame(workbook, f, host);
						return !mine || sameCache(mine.cache, raw.cache);
					}),
				);
			const item = { sheet: index, key, raw, source, name: raw.name };
			items.push({ ...item, ...(local && { local }) } as Item);
		}
		for (const local of frames) {
			if (claimed.has(local) || !unsent?.has(local)) continue;
			const raw = encodeFrame(workbook, local, host);
			const source = raw && sourceOf(workbook, raw, host);
			if (source) own.push({ sheet: index, raw, source, local, name: raw.name } as Item);
		}
	});
	return [...items, ...own];
}

/** The same source, for two entries that name one cache. */
function sameSource(a: Item, b: Item): boolean {
	if (a.raw.kind !== b.raw.kind || a.raw.cache.field !== b.raw.cache.field) return false;
	if ('table' in a.source)
		return (
			'table' in b.source &&
			a.source.table === b.source.table &&
			a.source.column === b.source.column
		);
	const { targets } = a.source;
	return (
		'targets' in b.source &&
		b.source.targets.some(({ pivot }) => targets.some((entry) => entry.pivot === pivot))
	);
}

/**
 * Two people can insert a slicer of one name at once: the later one, and its cache when that
 * filters something else, get a name of their own, the same for everyone.
 */
function uniqueNames(items: Item[]): Map<Item, string> {
	const pick = (base: string, taken: Set<string>, join: string): string => {
		for (let n = 1; ; n++) {
			const name = `${base.slice(0, 240)}${join}${n}`;
			if (taken.has(name.toLowerCase())) continue;
			taken.add(name.toLowerCase());
			return name;
		}
	};
	const names = new Set(items.map(({ raw }) => raw.name.toLowerCase()));
	const cacheNames = new Set(items.map(({ raw }) => raw.cache.name.toLowerCase()));
	const seen = new Set<string>();
	const owners = new Map<string, { name: string; item: Item }[]>();
	const out = new Map<Item, string>();
	for (const item of items) {
		const { raw } = item;
		const lower = raw.name.toLowerCase();
		if (seen.has(lower)) item.name = pick(raw.name, names, ' ');
		seen.add(lower);
		const list = owners.get(raw.cache.name.toLowerCase()) ?? [];
		owners.set(raw.cache.name.toLowerCase(), list);
		const owner = list.find((entry) => sameSource(entry.item, item));
		const name =
			owner?.name ?? (list.length ? pick(raw.cache.name, cacheNames, '') : raw.cache.name);
		if (!owner) list.push({ name, item });
		out.set(item, name);
	}
	return out;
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

function decodeView(item: Item, before: SlicerBook | undefined): View {
	const { raw, local: frame, cache, name, sheet } = item;
	const local = frame && modelOf(before, frame)?.view;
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
function decodeFrame(
	{ raw, local, name }: Item,
	others: readonly DrawingObject[],
): SlicerFrameObject {
	const anchor = clone(raw.anchor);
	if (local?.name === name)
		return jsonEqual(clone(local.anchor), anchor) ? local : { ...local, anchor };
	const box = { x: 0, y: 0, cx: 0, cy: 0 };
	const sourceXml = slicerFrameXml(raw.kind, name, nextFrameId(others), anchor, box);
	return { kind: raw.kind, anchor, name, sourceXml };
}

/**
 * Reads the slicers and timelines of the room into the workbook. Ones the room cannot carry (their
 * PivotTable is not shared), the placeholders of a file and those in `unsent` stay. Returns the
 * sheets that changed.
 */
export function applySlicers(
	workbook: Workbook,
	host: SlicerHost,
	unsent?: Set<unknown>,
): Set<number> {
	const before = workbook.slicers;
	const items: Item[] = [];
	const room = readRoom(workbook, host, unsent);
	const cacheNames = uniqueNames(room);
	const caches = new Map<string, Cache>();
	for (const item of room) {
		const name = cacheNames.get(item)!;
		const cache = caches.get(name) ?? decodeCache(workbook, item, name, before);
		if (!cache) continue;
		caches.set(name, cache);
		items.push({ ...item, cache });
	}
	const touched = new Set<number>();
	const views = new Map(items.map((item) => [item, decodeView(item, before)]));
	const names = new Set(items.map((item) => `${item.raw.kind}:${item.name}`));
	/** The views of this peer that stay: nothing in the room is about them. */
	const own = new Set<View>([...(before?.slicers ?? []), ...(before?.timelines ?? [])]);
	workbook.sheets.forEach((sheet, index) => {
		const sheetKey = host.sheetKeys[index];
		const frames = framesOf(sheet);
		const here = items.filter((item) => item.sheet === index);
		const known = sheetKey === undefined ? undefined : host.ids(sheetKey, 'slicers');
		known?.byKey.clear();
		if (known) known.read = true;
		if (!frames.length && !here.length) return;
		const replaced = new Map(
			here.flatMap((item) => (item.local ? [[item.local as object, item] as const] : [])),
		);
		const placed: { frame: SlicerFrameObject; key: string | undefined }[] = [];
		const place = (item: Item): SlicerFrameObject => {
			const { key } = item;
			const frame = decodeFrame(item, [...sheet.drawings, ...placed.map((other) => other.frame)]);
			if (frame !== item.local) touched.add(index);
			if (key === undefined) unsent?.add(frame);
			placed.push({ frame, key });
			return frame;
		};
		const next = sheet.drawings.flatMap((drawing): DrawingObject[] => {
			if (drawing.kind !== 'slicer' && drawing.kind !== 'timeline') return [drawing];
			const item = replaced.get(drawing);
			const model = modelOf(before, drawing);
			if (model && item) own.delete(model.view);
			if (item) return [place(item)];
			const stays =
				!model ||
				(!names.has(`${drawing.kind}:${drawing.name}`) &&
					(unsent?.has(drawing) ||
						(hasSource(workbook, model.cache) &&
							(sheetKey === undefined || !encodeFrame(workbook, drawing, host)))));
			if (stays) return [drawing];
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
