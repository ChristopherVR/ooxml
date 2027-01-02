// Model to shared document: writes only what differs, so a local edit becomes a minimal
// transaction and concurrent edits to other cells, rows or sheets are left alone. Call inside
// `doc.transact`.
import * as Y from 'yjs';
import type { LeftOutValue } from '../../collab/refusal';
import {
	type CellRange,
	formatAddress,
	normalizeRange,
	parseAddress,
	rangeContains,
} from '../address';
import { forEachCell, forEachCellInRange, getCell } from '../cells';
import type { Workbook, Worksheet } from '../model';
import { filledCells, isPivotFill } from '../pivot/output-marks';
import { PictureBridge } from './cell-pictures';
import { encodeCell, withoutResult } from './codec';
import { cacheAddress, cacheKey, readSharedCell, writeSettledCell } from './cached-cell';
import { SheetFormulas } from './sheet-formulas';
import { writeLines } from './lines';
import { restoreSheetNames, writeNames } from './names';
import {
	LIST_PARTS,
	LAST_VISIBLE,
	type ListPart,
	SCHEMA_VERSION,
	STAMPS,
	type SharedWorkbook,
	type Stamp,
	childMap,
	isKitList,
	isRecord,
	jsonEqual,
	newSheetMap,
	setIfChanged,
	sharedWorkbook,
	sheetPart,
	shares,
	stampOf,
	canShare,
} from './schema';
import { isDrawnList } from '../share/drawn';
import { drawingShareState } from '../share/state';
import type { LookHost } from '../share/look';
import type { StackHost } from '../share/stack';
import { type SheetEntry, type SheetKeys, reorder, sheetEntries } from './sheets';
import { PlacedStore, PrefixStore } from './keyed';
import { type PartHost, ownsLateFormats, writeSheetParts } from './sheet-parts';
import type { PictureMedia } from './picture-spec';
import { isRange } from './setting-checks';
import { SETTING_CODEC, hasSettings, writeSettings } from './settings';
import { type SlicerHost, writeSlicers } from './slicer-spec';
import { hasBook, writeBook } from './book';
import { noteNames } from './table-ids';
import { StyleBridge, sharedStyleKey } from './styles';

/** The entries of a list of one sheet. */
const listStore = (shared: SharedWorkbook, part: ListPart, sheetKey: string): PrefixStore =>
	isKitList(part)
		? new PlacedStore(shared.parts[part], sheetKey, part === 'objects' || part === 'models')
		: new PrefixStore(shared.parts[part], sheetKey);

/** Item identity and key minting of one sheet's keyed parts; `refuse` hears values left out. */
export const partHost = (
	shared: SharedWorkbook,
	keys: SheetKeys,
	sheetKey: string,
	media: PartHost['media'],
	refuse?: (value: LeftOutValue) => void,
): PartHost => ({
	store: (part) => listStore(shared, part, sheetKey),
	ids: (part) => keys.ids(sheetKey, part),
	mint: () => keys.mint(),
	media,
	silent: (part) => !shares(shared, stampOf(part)),
	...(refuse && { refuse: (part, field) => refuse({ part, field }) }),
});

/** What the order of a sheet's drawings needs. */
export const stackHost = (
	shared: SharedWorkbook,
	keys: SheetKeys,
	sheetKey: string,
): StackHost => ({
	stack: new PrefixStore(shared.stack, sheetKey),
	store: (part) => listStore(shared, part, sheetKey),
	ids: (part) => keys.ids(sheetKey, part),
	reorder,
});

/** What the theme, the calculation settings and the like need. */
export const lookHost = (
	shared: SharedWorkbook,
	sheetKeys: readonly (string | undefined)[],
	media: PictureMedia,
	refuse?: (value: LeftOutValue) => void,
): LookHost => ({
	look: shared.look,
	sheetKeys,
	media,
	settings: SETTING_CODEC,
	...(refuse && { refuse: (field) => refuse({ part: 'look', field }) }),
});

/** What reading and writing the slicers needs; `sheetKeys` follows the sheets of the workbook. */
export const slicerHost = (
	shared: SharedWorkbook,
	keys: SheetKeys,
	sheetKeys: readonly (string | undefined)[],
	refuse?: (value: LeftOutValue) => void,
): SlicerHost => ({
	sheetKeys,
	store: (sheetKey) => new PrefixStore(shared.parts.slicers, sheetKey),
	ids: (sheetKey, part) => keys.ids(sheetKey, part),
	mint: () => keys.mint(),
	...(refuse && { refuse: (field) => refuse({ part: 'slicers', field }) }),
});

/** What a write covers: the whole workbook, or one sheet (optionally only some cell ranges). */
export type WriteScope = { kind: 'all' } | { kind: 'sheet'; sheet: number; ranges?: CellRange[] };

export function writeDeferredCalculation(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
): void {
	const entries = sheetEntries(shared.sheets);
	const formulas = new SheetFormulas(entries);
	const styles = new StyleBridge(
		workbook,
		shared.styles,
		String(shared.meta.get('defaultStyle') ?? ''),
		false,
	);
	const pictures = new PictureBridge(workbook, shared.media, false);
	for (const sheet of workbook.sheets) {
		const key = keys.find(sheet, entries);
		const map = key === undefined ? undefined : childMap(shared.sheets, key);
		const cells = map && childMap(map, 'cells');
		if (!cells) continue;
		forEachCell(sheet, (cell, row, col) => {
			const entry = encodeCell(cell, styles.keyOf, pictures.refOf);
			if (entry) writeSettledCell(cells, formatAddress({ row, col }), entry, formulas);
		});
	}
}

const cellsOf = (shared: SharedWorkbook, keys: SheetKeys, workbook: Workbook, index: number) => {
	const sheet = workbook.sheets[index];
	const key = sheet && keys.find(sheet, sheetEntries(shared.sheets));
	const map = key === undefined ? undefined : childMap(shared.sheets, key);
	return map && childMap(map, 'cells');
};

const hasContent = (entry: unknown): boolean => isRecord(entry) && ('v' in entry || 'f' in entry);

/** Whether the room has no value in a cell of a sheet, by its index. */
export const isEmptyCell = (
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	index: number,
	address: string,
): boolean => !hasContent(cellsOf(shared, keys, workbook, index)?.get(address));

/** Removes only the named cells of one sheet, by its index. */
export function deleteSharedCells(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	index: number,
	addresses: readonly string[],
): void {
	const cells = cellsOf(shared, keys, workbook, index);
	for (const address of cells ? addresses : []) {
		cells?.delete(address);
		cells?.delete(cacheKey(address));
	}
}

/** Says that the room shares everything: a whole workbook is about to be written into it. */
export function shareAll({ meta, look }: SharedWorkbook): void {
	setIfChanged(meta, 'v', SCHEMA_VERSION);
	for (const stamp of STAMPS) if (canShare(stamp)) setIfChanged(meta, stamp, 1);
	if (canShare('look')) setIfChanged(look, 'whole', 1);
}

/**
 * Of `stamps`, the kinds this peer has something of now is what the room shares from now on, and
 * unless `bare`, what it has is added. An older room becomes a newer one by this and by nothing else:
 * never as part of an edit, since undoing that would take away what everybody shares by then. A kind
 * nobody here has anything of stays open, or the one who has some would lose it on joining.
 */
export function beginSharing(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	stamps: readonly Stamp[],
	bare: boolean,
): void {
	// A trial in a room of its own: what gets no entry there cannot be shared.
	const { parts, media, stack } = sharedWorkbook(new Y.Doc());
	const lists = new Set(stamps.filter((stamp) => stamp !== 'settings' && stamp !== 'rules'));
	writeOwnItems({ ...shared, parts, media, stack }, keys, workbook, lists);
	const entries = sheetEntries(shared.sheets);
	const sheetKeys = workbook.sheets.map((sheet) => keys.find(sheet, entries));
	const { kit } = drawingShareState;
	const pictures = new PictureBridge(workbook, shared.media, true);
	const lateFormats = workbook.sheets.some((sheet, index) => {
		const key = sheetKeys[index];
		return key !== undefined && ownsLateFormats(sheet, partHost(shared, keys, key, pictures));
	});
	const own = stamps.filter(
		(stamp) =>
			// One that the room has in `xlsx:cf` is nothing of its own.
			(stamp === 'rules' && lateFormats) ||
			// Only by a change: whose theme an older room has, nobody can say.
			(stamp === 'look' && kit?.startLook(workbook, lookHost(shared, sheetKeys, pictures))) ||
			LIST_PARTS.some((part) => stampOf(part) === stamp && parts[part].size > 0) ||
			(stamp === 'settings' && (hasBook(workbook) || workbook.sheets.some(hasSettings))),
	);
	for (const stamp of own) setIfChanged(shared.meta, stamp, 1);
	if (!bare && own.length) writeOwnItems(shared, keys, workbook, new Set(own));
}

/**
 * What this peer knows of how controls go with the cells and a room of an earlier release does not
 * say, as what writes it: never as part of an edit, whose undo would take it away for everybody.
 */
export function missingFits(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
): (() => void)[] {
	if (!shares(shared, 'controls')) return [];
	return workbook.sheets.flatMap((sheet) => {
		const controls = sheet.drawings.filter((item) => item.kind === 'formControl' && item.editAs);
		const sheetKey = controls.length ? keys.find(sheet, sheetEntries(shared.sheets)) : undefined;
		if (sheetKey === undefined) return [];
		const store = new PlacedStore(shared.parts.controls, sheetKey);
		const { byItem } = keys.ids(sheetKey, 'controls');
		return controls.flatMap((control) => {
			const key = byItem.get(control);
			if (key === undefined || control.kind !== 'formControl' || !store.lacksFit(key)) return [];
			return [() => store.noteFit(key, control.editAs)];
		});
	});
}

/** Adds what this peer has of what `stamps` stand for; nothing of the room is replaced or deleted. */
function writeOwnItems(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	stamps: ReadonlySet<Stamp>,
): void {
	const entries = sheetEntries(shared.sheets);
	const pictures = new PictureBridge(workbook, shared.media, true);
	const settings = stamps.has('settings');
	const known = workbook.sheets.map((sheet) => {
		const key = keys.find(sheet, entries);
		const map = key === undefined ? undefined : childMap(shared.sheets, key);
		if (key === undefined || !map) return undefined;
		if (settings) writeSettings(sheetPart(map, 'props'), sheet, true);
		const host = { ...partHost(shared, keys, key, pictures), own: true };
		writeSheetParts(sheet, host, (part) => stamps.has(stampOf(part)));
		return key;
	});
	if (settings) writeBook(shared.book, workbook, true);
	if (stamps.has('slicers'))
		writeSlicers(workbook, { ...slicerHost(shared, keys, known), own: true });
	if (LIST_PARTS.some((part) => isDrawnList(part) && stamps.has(stampOf(part))))
		writeStacks(shared, keys, workbook, known);
}

/** Positions a range covers are probed one by one up to this size; larger ranges scan. */
const PROBE_LIMIT = 4096;

/**
 * Writes what an edit changed, of the kinds the room shares. Without `results`, a formula's result
 * alone is not written, and a new formula goes without one: a sheet view changes what SUBTOTAL and
 * formulas on sorted rows show, and that is its user's own. Peers calculate results themselves.
 */
export function writeWorkbook(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	scope: WriteScope,
	results = true,
): void {
	const { meta, sheets } = shared;
	const settings = shares(shared, 'settings');
	if (settings) writeBook(shared.book, workbook);
	let defaultKey = meta.get('defaultStyle');
	if (typeof defaultKey !== 'string') {
		const base = workbook.styles[0];
		defaultKey = base ? sharedStyleKey(base) : '';
		meta.set('defaultStyle', defaultKey);
	}
	const styles = new StyleBridge(workbook, shared.styles, defaultKey as string, true);
	styles.keyOf(0);
	const pictures = new PictureBridge(workbook, shared.media, true);
	const entries = sheetEntries(sheets);
	const known = workbook.sheets.map((sheet) => keys.find(sheet, entries));
	const full = scope.kind === 'all' || known.some((key) => key === undefined || !sheets.has(key));
	if (full) setIfChanged(meta, 'date1904', workbook.date1904);
	const keyList = workbook.sheets.map((sheet) => keys.resolve(sheet, entries, sheets, full));
	const formulas = new SheetFormulas(entries, { workbook, keys: keyList });

	if (full) {
		const live = new Set(keyList);
		// Together, several deletions can remove every visible sheet. Each editor
		// nominates one survivor in the same Y.Map entry, even with more than two tabs.
		const visible = keyList.filter((_, i) => workbook.sheets[i]?.state === 'visible');
		const before = entries.filter((entry) => entry.state === 'visible').length;
		if (visible.length > 0 && visible.length < before)
			meta.set(LAST_VISIBLE, { sheet: visible[0], writer: meta.doc?.clientID });
		else if (visible.length > before && visible.length > 1) meta.delete(LAST_VISIBLE);
		keys.keepOnly(live);
		for (const key of [...sheets.keys()]) if (!live.has(key)) sheets.delete(key);
		for (const map of [...LIST_PARTS.map((part) => shared.parts[part]), shared.stack])
			for (const key of [...map.keys()])
				if (!live.has(key.slice(0, key.indexOf('/')))) map.delete(key);
	}
	workbook.sheets.forEach((sheet, index) => {
		const key = keyList[index];
		if (key === undefined) return;
		let map = childMap(sheets, key);
		const created = !map;
		if (!map) {
			map = newSheetMap();
			sheets.set(key, map);
		}
		if (!full && !created && scope.kind === 'sheet' && scope.sheet !== index) {
			writeProps(map, sheet, settings);
			return;
		}
		writeProps(map, sheet, settings);
		const ranges = !full && scope.kind === 'sheet' ? scope.ranges : undefined;
		writeContents({ shared, keys, styles, pictures, results, formulas }, sheet, key, map, ranges);
	});
	// A slicer can filter a PivotTable of a later sheet, so all of those have their keys by now.
	const cellsOnly = !full && scope.kind === 'sheet' && scope.ranges !== undefined;
	if (!cellsOnly && shares(shared, 'slicers'))
		writeSlicers(workbook, slicerHost(shared, keys, keyList));
	if (!cellsOnly)
		writeStacks(
			shared,
			keys,
			workbook,
			keyList,
			!full && scope.kind === 'sheet' ? scope.sheet : undefined,
		);
	const { kit } = drawingShareState;
	kit?.writeNamedStyles(workbook, shared.styles);
	if (!cellsOnly && shares(shared, 'look'))
		kit?.writeLook(workbook, lookHost(shared, keyList, pictures), full);
	writeOrder(sheets, keyList, entries);
	writeNames(shared.names, workbook.definedNames, (index) => keyList[index], formulas);
	if (!cellsOnly) noteNames({ shared, keys });
}

/** Republish only the elected sheet. The rest of the local workbook may already be stale. */
export function restoreVisibleSheet(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	{ index, sheet, key }: { index: number; sheet: Worksheet; key: string },
	results: boolean,
): void {
	const held = childMap(shared.sheets, key);
	if (held && sheetPart(held, 'props').get('state') !== 'visible') {
		sheetPart(held, 'props').set('state', 'visible');
		return;
	}
	const entries = sheetEntries(shared.sheets);
	const map = held ?? newSheetMap();
	if (!held) shared.sheets.set(key, map);
	writeProps(map, sheet, shares(shared, 'settings'));
	const styles = new StyleBridge(
		workbook,
		shared.styles,
		String(shared.meta.get('defaultStyle') ?? ''),
		true,
	);
	const pictures = new PictureBridge(workbook, shared.media, true);
	writeContents(
		{ shared, keys, styles, pictures, results, formulas: new SheetFormulas(entries) },
		sheet,
		key,
		map,
	);
	const sheetKeys = workbook.sheets.map((_, i) => (i === index ? key : undefined));
	if (shares(shared, 'slicers')) writeSlicers(workbook, slicerHost(shared, keys, sheetKeys));
	writeStacks(shared, keys, workbook, sheetKeys, index);
	const order = workbook.sheets
		.map((s) => keys.find(s, entries))
		.filter((k): k is string => k !== undefined && shared.sheets.has(k));
	writeOrder(shared.sheets, order, entries);
	restoreSheetNames(shared.names, workbook.definedNames, index, key);
}

function writeContents(
	{
		shared,
		keys,
		styles,
		pictures,
		results,
		formulas,
	}: {
		shared: SharedWorkbook;
		keys: SheetKeys;
		styles: StyleBridge;
		pictures: PictureBridge;
		results: boolean;
		formulas: SheetFormulas;
	},
	sheet: Worksheet,
	key: string,
	map: Y.Map<unknown>,
	ranges?: CellRange[],
): void {
	writeLines(
		sheet,
		{
			rows: sheetPart(map, 'rows'),
			cols: sheetPart(map, 'cols'),
			merges: sheetPart(map, 'merges'),
		},
		styles.keyOf,
	);
	const written = writeCells(
		sheet,
		sheetPart(map, 'cells'),
		styles.keyOf,
		pictures.refOf,
		ranges,
		results,
		formulas,
		ranges ? [] : releasedAreas(shared, keys, key, sheet),
	);
	writeSheetParts(
		sheet,
		{
			...partHost(shared, keys, key, pictures),
			cells: { written, filled: (range) => filledCells(sheet, range) },
		},
		(part) =>
			shares(shared, stampOf(part)) &&
			// A cell-range edit (typing, paste, format) cannot change these.
			!(ranges && (part === 'pivots' || isDrawnList(part))),
	);
}

/** Writes the order of the drawings, of every sheet or of one. */
function writeStacks(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	sheetKeys: readonly (string | undefined)[],
	only?: number,
): void {
	const { kit } = drawingShareState;
	workbook.sheets.forEach((sheet, index) => {
		const key = sheetKeys[index];
		if (key !== undefined && (only === undefined || only === index))
			kit?.writeStack(sheet, stackHost(shared, keys, key));
	});
}

function writeProps(map: Y.Map<unknown>, sheet: Worksheet, settings: boolean): void {
	const props = sheetPart(map, 'props');
	setIfChanged(props, 'name', sheet.name);
	setIfChanged(props, 'sheetId', sheet.sheetId);
	setIfChanged(props, 'state', sheet.state);
	setIfChanged(props, 'tab', sheet.tabColor ? structuredClone(sheet.tabColor) : undefined);
	setIfChanged(props, 'rh', sheet.defaultRowHeight);
	setIfChanged(props, 'cw', sheet.defaultColWidth);
	setIfChanged(props, 'threadedCommentsXml', sheet.threadedCommentsXml);
	if (settings) writeSettings(props, sheet);
}

function writeOrder(sheets: Y.Map<unknown>, keyList: string[], entries: SheetEntry[]): void {
	const orders = new Map(entries.map((entry) => [entry.key, entry.order]));
	const current = keyList.map((key) => {
		const props = childMap(sheets, key);
		return props && childMap(props, 'props')?.has('order') ? orders.get(key) : undefined;
	});
	for (const [index, order] of reorder(current)) {
		const key = keyList[index];
		const props = key === undefined ? undefined : childMap(sheets, key);
		if (props) sheetPart(props, 'props').set('order', order);
	}
}

const contentOf = (entry: unknown): unknown[] =>
	isRecord(entry) ? [entry['v'], entry['t'], entry['f']] : [undefined, undefined, undefined];
const sameContent = (a: unknown, b: unknown): boolean => {
	const other = contentOf(b);
	return contentOf(a).every((part, n) => part === other[n]);
};

/**
 * Where the room still has a report of `sheet` that this write moves, shrinks or removes. What is
 * there now was put there by the edit, even when it equals what the report had drawn.
 */
function releasedAreas(
	shared: SharedWorkbook,
	keys: SheetKeys,
	sheetKey: string,
	sheet: Worksheet,
): CellRange[] {
	const out: CellRange[] = [];
	for (const id of keys.ids(sheetKey, 'pivots').byKey.keys()) {
		const entry = shared.parts.pivots.get(`${sheetKey}/${id}`);
		const location = isRecord(entry) && isRecord(entry.d) ? entry.d.location : undefined;
		if (!isRange(location)) continue;
		if (!sheet.pivotTables?.some((pivot) => rangeInside(location, pivot.location)))
			out.push(location);
	}
	return out;
}
const rangeInside = (inner: CellRange, outer: CellRange): boolean =>
	rangeContains(outer, inner.start) && rangeContains(outer, inner.end);

/** Returns the cells whose value or formula changed, not those that only got another format. */
function writeCells(
	sheet: Worksheet,
	cells: Y.Map<unknown>,
	keyOf: (styleId: number | undefined) => string | undefined,
	refOf: PictureBridge['refOf'],
	ranges: CellRange[] | undefined,
	results: boolean,
	formulas: SheetFormulas,
	released: readonly CellRange[],
): ReadonlySet<string> {
	const written = new Set<string>();
	const remove = (key: string): void => {
		if (hasContent(cells.get(key))) written.add(key);
		cells.delete(key);
	};
	/** Written again though equal: the old entry would pass for the drawing of the report. */
	const retyped = (row: number, col: number): boolean =>
		released.some((range) => rangeContains(range, { row, col })) &&
		!sheet.pivotTables?.some(({ location }) => rangeContains(location, { row, col }));
	const write = (row: number, col: number): string => {
		const key = formatAddress({ row, col });
		const cell = getCell(sheet, row, col);
		let value = cell && encodeCell(cell, keyOf, refOf);
		const raw = readSharedCell(cells, key);
		const known = formulas.read(raw);
		// Each peer draws these itself; see `pivotFills`.
		if (isPivotFill(sheet, key, cell) && !hasContent(known)) return key;
		if (!results && value?.f !== undefined) {
			value = withoutResult(value);
			if (isRecord(known) && jsonEqual(value, withoutResult(known))) return key;
		}
		if (!jsonEqual(value, known)) {
			if (!sameContent(value, known)) written.add(key);
			setIfChanged(cells, key, value && formulas.write(value, raw));
			cells.delete(cacheKey(key));
		} else if (hasContent(value) && retyped(row, col)) cells.set(key, value);
		return key;
	};
	if (!ranges) {
		const live = new Set<string>();
		forEachCell(sheet, (_cell, row, col) => live.add(write(row, col)));
		for (const key of [...cells.keys()]) if (!live.has(cacheAddress(key) ?? key)) remove(key);
		return written;
	}
	for (const raw of ranges) {
		const range = normalizeRange(raw);
		const area = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
		if (area <= PROBE_LIMIT) {
			for (let row = range.start.row; row <= range.end.row; row++)
				for (let col = range.start.col; col <= range.end.col; col++) write(row, col);
			continue;
		}
		const live = new Set<string>();
		forEachCellInRange(sheet, range, (_cell, row, col) => live.add(write(row, col)));
		for (const key of [...cells.keys()]) {
			const at = parseAddress(key);
			if (!live.has(key) && at && rangeContains(range, at)) {
				remove(key);
				cells.delete(cacheKey(key));
			}
		}
	}
	return written;
}
