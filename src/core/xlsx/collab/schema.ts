// The shared workbook schema. Top-level Yjs maps (top-level types never conflict when two
// peers initialise a room at once, unlike nested maps created concurrently):
//   xlsx:meta    { v: schema version, defaultStyle: style key, date1904, sheet:lastVisible, table notes }
//   xlsx:styles  style key -> resolved CellStyle (content-addressed, see styles.ts)
//   xlsx:names   `${sheetKey}!${lower-case name}` -> NameEntry
//   xlsx:sheets  sheet key -> Y.Map { props, cells, rows, cols, merges }
//   xlsx:comments, xlsx:replies, xlsx:cf, xlsx:dv, xlsx:links, xlsx:tables, xlsx:charts, xlsx:ink,
//   xlsx:pivots (PivotTables, see pivot-spec.ts), xlsx:pictures (floating pictures, picture-spec.ts),
//   xlsx:views (named sheet views by id, view-spec.ts), xlsx:slicers (slicers and timelines, by the
//   sheet that draws them, slicer-spec.ts), xlsx:shapes (shapes, text boxes, WordArt, connectors
//   and groups, share/shape-share.ts), xlsx:controls (form controls, share/control-share.ts),
//   xlsx:diagrams (SmartArt, share/diagram-share.ts), xlsx:objects (embedded Office documents,
//   share/object-share.ts), xlsx:models (3D models, share/model-share.ts), xlsx:linked (pictures at a
//   web address, share/linked-share.ts), xlsx:chartex (waterfall, treemap and the other extended
//   charts, share/chart-ex-share.ts), xlsx:rules (conditional formats that earlier releases keep as
//   read or would save as rules Excel refuses, `isLateFormat` in part-specs.ts; the others are in
//   xlsx:cf, and both are one list with one key per format, format-store.ts)
//                `${sheetKey}/${item key}` -> { i, d } (keyed object lists, see part-specs.ts)
//                Those from xlsx:shapes to xlsx:chartex have two values per item: what it is, and
//                under `${item key}@` its place `{ i, a }` (`PlacedStore`), so moving one and
//                changing it are two changes.
//                A control or a group can have a third under `${item key}~`, for what earlier
//                releases cannot take in these (`PlacedStore`).
//                A document or a model also has `${item key}+` for membership, since a content edit
//                can resize it.
//   xlsx:stack   `${sheetKey}/${list}:${item key}` -> number, the order in which the drawings of a
//                sheet lie on each other, whatever list they are in (share/stack.ts)
//   xlsx:look    theme, calculation and outline settings, background and header pictures, custom
//                views: one plain value each (share/look.ts); `n:` keys of xlsx:styles are the named
//                cell styles (share/named-styles.ts)
//   xlsx:book    workbook settings: document properties, structure protection (book.ts)
//   `meta.parts = 1` stamps rooms whose writers share the lists; `meta.ink = 1` those that also
//   share ink (written by a later build), so ink of an older room's peers is never dropped;
//   `meta.settings = 1` those that share sheet and workbook settings and floating pictures;
//   `meta.views = 1` those that share named sheet views; `meta.slicers = 1` slicers and timelines;
//   `meta.rules = 1` the conditional formats of `xlsx:rules`;
//   `meta.shapes`, `meta.controls`, `meta.diagrams`, `meta.objects`, `meta.models`, `meta.linked`
//   and `meta.chartex` those lists, `meta.look = 1` the look (see `STAMPS`).
// A sheet key is a stable id minted by the peer that added the sheet (never its name or index).
// Inside a sheet: `props` (Y.Map: name, sheetId, order, state, tab, rh, cw and the settings of
// settings.ts), `cells` (`A1` ->
// CellEntry), `rows` (1-based row number -> RowEntry), `cols` (`C:E` span -> ColEntry) and
// `merges` (`A1:B2` -> true). Entries are plain JSON, so a cell is replaced atomically.
// A `cache:A1` entry in `cells` can overlay a settled calculation on a matching base cell.
import * as Y from 'yjs';
import { drawingShareState } from '../share/state';
import { KIT_LISTS, type KitList } from '../share/drawn';

export const SCHEMA_VERSION = 1;

export const META = 'xlsx:meta';
/** A sheet-list note. Like table notes, this must not force a reload of unrelated cells. */
export const LAST_VISIBLE = 'sheet:lastVisible';
export const STYLES = 'xlsx:styles';
export const NAMES = 'xlsx:names';
export const SHEETS = 'xlsx:sheets';
export const STACK = 'xlsx:stack';
/** Picture and embedded package bytes by content hash (cell-pictures.ts), kept out of undo. */
export const MEDIA = 'xlsx:media';
/** Workbook settings: document properties and structure protection (book.ts). */
export const BOOK = 'xlsx:book';
/** Theme, calculation and what else is of the look of the workbook (share/look.ts). */
export const LOOK = 'xlsx:look';

export const SHEET_PARTS = ['props', 'cells', 'rows', 'cols', 'merges'] as const;

/**
 * The object-list parts (see part-specs.ts). Each is a top-level map named `xlsx:<part>` shared by
 * every sheet, with entries keyed `${sheetKey}/${item}`, so no peer ever has to create one: rooms
 * written before these parts existed, and two peers writing first at once, converge.
 */
export const LIST_PARTS = [
	'comments',
	'replies',
	'cf',
	'dv',
	'links',
	'tables',
	'charts',
	'ink',
	'pivots',
	'pictures',
	'views',
	'slicers',
	'rules',
	...KIT_LISTS,
] as const;
export type ListPart = (typeof LIST_PARTS)[number];
export type SheetPart = (typeof SHEET_PARTS)[number];

/**
 * What each later build added to a room, by the stamp of `xlsx:meta` its writers set. A room without
 * a stamp leaves what each peer has of it alone, and a peer that sees one appear publishes what it
 * has of its own (see `bind.ts`): the room says nothing about those items yet.
 */
export const STAMPS = [
	'parts',
	'ink',
	'pivots',
	'settings',
	'views',
	'slicers',
	'rules',
	...KIT_LISTS,
	'look',
] as const;
export type Stamp = (typeof STAMPS)[number];

/**
 * In `xlsx:meta`: the room had `xlsx:rules` from the start, so an empty one means that there are no
 * such formats. Without it, somebody can have taken back the first one of a room that an earlier
 * release started, which was never told of those in its own file.
 */
export const ALL_RULES = 'rules:all';

export const isKitList = (name: string): name is KitList =>
	(KIT_LISTS as readonly string[]).includes(name);

/** Whether this peer can share `stamp`: some drawings need the workbook entry (`share/kit.ts`). */
export const canShare = (stamp: Stamp): boolean =>
	isKitList(stamp)
		? drawingShareState.kit?.lists[stamp] !== undefined
		: stamp !== 'look' || drawingShareState.kit !== undefined;

/** Whether the room's writers, and this one, share what `stamp` stands for. */
export const shares = (shared: SharedWorkbook, stamp: Stamp): boolean =>
	shared.meta.get(stamp) === 1 && canShare(stamp);

/** The lists of `LIST_PARTS` that came with a stamp of their own; the others came with `parts`. */
export const stampOf = (part: ListPart): Stamp =>
	part === 'pictures'
		? 'settings'
		: (STAMPS as readonly string[]).includes(part)
			? (part as Stamp)
			: 'parts';

export interface SharedWorkbook {
	meta: Y.Map<unknown>;
	styles: Y.Map<unknown>;
	names: Y.Map<unknown>;
	sheets: Y.Map<unknown>;
	parts: Record<ListPart, Y.Map<unknown>>;
	/** The stacking order of a sheet's drawings of every kind (share/stack.ts). */
	stack: Y.Map<unknown>;
	media: Y.Map<unknown>;
	book: Y.Map<unknown>;
	look: Y.Map<unknown>;
}

/** The workbook's top-level maps in `doc`. */
export function sharedWorkbook(doc: Y.Doc): SharedWorkbook {
	return {
		meta: doc.getMap<unknown>(META),
		styles: doc.getMap<unknown>(STYLES),
		names: doc.getMap<unknown>(NAMES),
		sheets: doc.getMap<unknown>(SHEETS),
		parts: Object.fromEntries(
			LIST_PARTS.map((part) => [part, doc.getMap<unknown>(`xlsx:${part}`)]),
		) as Record<ListPart, Y.Map<unknown>>,
		stack: doc.getMap<unknown>(STACK),
		media: doc.getMap<unknown>(MEDIA),
		book: doc.getMap<unknown>(BOOK),
		look: doc.getMap<unknown>(LOOK),
	};
}

/**
 * Every top-level map, for an UndoManager scope or deep observers. The media map is left out: its
 * entries are immutable, and an undo must never remove bytes another cell names.
 */
export const sharedTypes = (shared: SharedWorkbook): Y.Map<unknown>[] => [
	shared.meta,
	shared.styles,
	shared.names,
	shared.sheets,
	...LIST_PARTS.map((part) => shared.parts[part]),
	shared.stack,
	shared.book,
	shared.look,
];

/** The name of each map of `sharedTypes`, in the same order. */
export const SHARED_TOPS = [
	'meta',
	'styles',
	'names',
	'sheets',
	...LIST_PARTS,
	'stack',
	'book',
	'look',
] as const;
export type SharedTop = (typeof SHARED_TOPS)[number];

/** A nested map, or undefined when the entry is missing or malformed. */
export function childMap(parent: Y.Map<unknown>, key: string): Y.Map<unknown> | undefined {
	const value = parent.get(key);
	return value instanceof Y.Map ? (value as Y.Map<unknown>) : undefined;
}

/** A sheet's part map, created when missing (only ever by a writer, inside a transaction). */
export function sheetPart(sheet: Y.Map<unknown>, part: SheetPart): Y.Map<unknown> {
	const existing = childMap(sheet, part);
	if (existing) return existing;
	const created = new Y.Map<unknown>();
	sheet.set(part, created);
	return created;
}

/** A new sheet map with all its parts, so no other peer ever has to create them. */
export function newSheetMap(): Y.Map<unknown> {
	const sheet = new Y.Map<unknown>();
	for (const part of SHEET_PARTS) sheet.set(part, new Y.Map<unknown>());
	return sheet;
}

/** Deep equality of JSON entries (key order ignored). */
export function jsonEqual(a: unknown, b: unknown): boolean {
	if (a === b) return true;
	if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false;
	if (Array.isArray(a) !== Array.isArray(b)) return false;
	const ka = Object.keys(a).filter((k) => (a as Record<string, unknown>)[k] !== undefined);
	const kb = Object.keys(b).filter((k) => (b as Record<string, unknown>)[k] !== undefined);
	if (ka.length !== kb.length) return false;
	return ka.every((k) =>
		jsonEqual((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k]),
	);
}

/** Sets `key` only when its JSON value differs; returns whether it wrote. */
export function setIfChanged(map: Y.Map<unknown>, key: string, value: unknown): boolean {
	if (value === undefined) {
		if (!map.has(key)) return false;
		map.delete(key);
		return true;
	}
	if (jsonEqual(map.get(key), value)) return false;
	map.set(key, value);
	return true;
}

export const isRecord = (value: unknown): value is Record<string, unknown> =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

/** The keys of `map` a transaction wrote or deleted, lost writes included. */
export const changedKeys = (
	transaction: Y.Transaction | null | undefined,
	map: Y.Map<unknown>,
): ReadonlySet<string | null> =>
	transaction?.changed.get(map as unknown as Parameters<typeof transaction.changed.get>[0]) ??
	new Set();
