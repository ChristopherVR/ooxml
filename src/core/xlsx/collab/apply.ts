// Shared document to model, in place: only what a transaction touched is re-read, the sheet
// objects the views hold stay the same, and everything the shared schema does not carry (ActiveX
// controls, zoom and scroll position) is left as it was.
import { type CellRange, formatAddress, parseAddress } from '../address';
import { deleteCell, forEachCell, getCell, isSpilledCell, putCell } from '../cells';
import { moveAddedSheetBinding } from '../vba-source-state';
import type { ExternalChange } from '../edit/external';
import type { DefinedName, Workbook, Worksheet } from '../model';
import { followSharedReports } from '../slicer/follow';
import { createWorksheet } from '../workbook';
import { PictureBridge } from './cell-pictures';
import { decodeCell, encodeCell } from './codec';
import { readSharedCell } from './cached-cell';
import { SheetFormulas } from './sheet-formulas';
import { type Dirty, mayRename, touches, sheetDirty } from './dirty';
import { PrefixStore } from './keyed';
import { isDrawnList } from '../share/drawn';
import { applyColumns, applyMerges, applyRows } from './lines';
import { ownNames, readNames } from './names';
import {
	type ListPart,
	type SharedWorkbook,
	childMap,
	isRecord,
	jsonEqual,
	shares,
	stampOf,
} from './schema';
import { applySheetParts } from './sheet-parts';
import { applySettings, numberRules } from './settings';
import { applyBook } from './book';
import { applySlicers } from './slicer-spec';
import { holdTables, separateTables, tablesInFormulas } from './table-ids';
import { applyViews } from './view-spec';
import { lookHost, partHost, slicerHost, stackHost } from './write';
import { drawingShareState } from '../share/state';
import type { LeftOutValue } from '../../collab/refusal';

import { type SheetEntry, type SheetKeys, sheetEntries } from './sheets';
import { StyleBridge, defaultStyleOf, isCellStyle } from './styles';

type Touched = { sheet: number; row: number; col: number };

/**
 * Applies `dirty` to the workbook; undefined when nothing in the model changed. Each value a peer
 * wrote that fails its field's check is left out and told to `refuse`.
 */
export function applyShared(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	dirty: Dirty,
	label = 'Remote change',
	refuse?: (value: LeftOutValue) => void,
	/** What this peer has of its own that the room was not told of yet (see `own-items.ts`). */
	unsent?: Set<unknown>,
): ExternalChange | undefined {
	if (!['string', 'undefined'].includes(typeof shared.meta.get('defaultStyle')))
		refuse?.({ part: 'styles', field: 'default' });
	const styles = new StyleBridge(workbook, shared.styles, defaultStyleOf(shared.meta), false);
	const pictures = new PictureBridge(workbook, shared.media, false);
	const entries = sheetEntries(shared.sheets);
	const formulas = new SheetFormulas(entries);
	let structural = false;
	/**
	 * For what the workbook is whole without: when it cannot be read it is left out, as one bad item
	 * is, where a failure in the sheets, their cells or lists ends the read.
	 */
	const safely = <T>(part: string, run: () => T): T | undefined => {
		try {
			return run();
		} catch {
			refuse?.({ part, field: 'entry' });
			return undefined;
		}
	};
	const completeList = entries.length === shared.sheets.size;
	const listBefore = [...workbook.sheets];
	const naming = shares(shared, 'parts') && mayRename(dirty);
	const tablesBefore = naming ? tablesInFormulas(workbook) : '';
	const followTables = naming
		? holdTables(workbook, (sheet) => {
				const key = keys.find(sheet, entries);
				return key === undefined ? undefined : keys.ids(key, 'tables');
			})
		: undefined;
	if (dirty.all || dirty.list) {
		if (!completeList) refuse?.({ part: 'sheets', field: 'entry' });
		else structural = applyList(workbook, keys, entries);
	}
	// A restored tab can also change another tab's suffix. Re-read formulas
	// referring to either tab even if their own Yjs entries did not change.
	if (!dirty.all && structural) {
		for (const { key, map } of entries) {
			const cells = childMap(map, 'cells');
			if (cells)
				for (const [address, raw] of cells)
					if (isRecord(raw) && raw.tabs) sheetDirty(dirty, key).cells.add(address);
		}
	}
	const date1904 = shared.meta.get('date1904');
	if (dirty.all && typeof date1904 === 'boolean') workbook.date1904 = date1904;

	const indexOf = new Map<string, number>();
	workbook.sheets.forEach((sheet, index) => {
		const key = keys.find(sheet, entries);
		if (key !== undefined) indexOf.set(key, index);
	});
	const touched: Touched[] = [];
	const ranges: CellRange[] = [];
	const sheetsTouched = new Set<number>();
	/** The sheets whose views are matched to the tables and the AutoFilter again. */
	const viewed = new Set<string>();
	let reports = false;
	/** Parts of a sheet that came before its entry was whole were passed over: it is read in full. */
	const added = new Set<string>();
	for (const [key, index] of indexOf)
		if (!listBefore.includes(workbook.sheets[index]!)) added.add(key);
	const visit = dirty.all
		? entries.map((e) => e.key)
		: [...new Set([...dirty.sheets.keys(), ...added])];
	for (const key of visit) {
		const index = indexOf.get(key);
		const sheet = index === undefined ? undefined : workbook.sheets[index];
		const map = childMap(shared.sheets, key);
		if (!sheet || index === undefined || !map) continue;
		// Chart sheets and XLM sheets have no grid. The only shared changes
		// we can save for them are workbook-level tab properties.
		if (sheet.carriedSheet) continue;
		const part = dirty.sheets.get(key);
		const full = dirty.all || !part || part.full || added.has(key);
		const rows = childMap(map, 'rows');
		if (rows && (full || part.rows.size)) {
			applyRows(sheet, rows, styles.idOf, full ? undefined : part.rows);
			structural = true;
		}
		const cols = childMap(map, 'cols');
		if (cols && (full || part.cols)) {
			applyColumns(sheet, cols, styles.idOf);
			structural = true;
		}
		const merges = childMap(map, 'merges');
		if (merges && (full || part.merges)) {
			applyMerges(sheet, merges);
			sheetsTouched.add(index);
		}
		const props = childMap(map, 'props');
		if (
			props &&
			shares(shared, 'settings') &&
			(full || part.settings) &&
			applySettings(
				props,
				sheet,
				(field) => refuse?.({ part: 'settings', field }),
				unsent?.has(sheet),
			)
		) {
			// A filter, frozen panes or page setup change the layout views draw.
			structural = true;
			sheetsTouched.add(index);
		}
		const unread = (name: ListPart): boolean =>
			!full && part.unread.has(name) && !part.parts.has(name);
		const wants = (name: ListPart): boolean =>
			shares(shared, stampOf(name)) &&
			(full ||
				part.parts.has(name) ||
				part.unread.has(name) ||
				// Without a number in `kept` any more, a rule has the one of its entry again.
				(name === 'rules' && part.settings) ||
				// What embedded documents take of their limit is not left for 3D models.
				(name === 'models' && part.parts.has('objects')));
		if (wants('pivots')) reports = true;
		const host = {
			...partHost(shared, keys, key, pictures, refuse),
			...(unsent && { unsent }),
			unread,
		};
		if (applySheetParts(sheet, host, wants)) sheetsTouched.add(index);
		if (
			props &&
			shares(shared, 'settings') &&
			(full || part.settings || wants('cf') || wants('rules')) &&
			numberRules(props, sheet)
		)
			sheetsTouched.add(index);
		// A view names tables and the AutoFilter, so it is matched to them again when they change.
		if (full || part.settings || part.parts.has('views') || part.parts.has('tables'))
			viewed.add(key);
		const cells = childMap(map, 'cells');
		if (!cells) continue;
		const put = (address: string): void => {
			const at = parseAddress(address);
			if (!at || formatAddress(at) !== address) return;
			const raw = formulas.read(readSharedCell(cells, address));
			const local = getCell(sheet, at.row, at.col);
			const previous = local && encodeCell(local, styles.keyOf, pictures.refOf);
			if (local && jsonEqual(previous, raw)) return;
			const cell = raw === undefined ? undefined : decodeCell(raw, styles.idOf, pictures.pictureOf);
			if (!cell && cells.has(address)) {
				// An unreadable replacement is not a deletion.
				refuse?.({ part: 'cells', field: 'entry' });
				return;
			}
			if (cell) {
				if (isRecord(raw) && raw.p !== undefined && !cell.inCellPicture) {
					refuse?.({ part: 'cells', field: 'picture' });
					if (local) return;
				}
				// A style-only change carries no package-local metadata ids. Keep
				// rich values, cell metadata and unshared pictures with their data.
				if (local && previous && isRecord(raw) && jsonEqual({ ...previous, s: raw.s }, raw)) {
					if (local.valueMetadata !== undefined) cell.valueMetadata = local.valueMetadata;
					if (local.cellMetadata !== undefined) cell.cellMetadata = local.cellMetadata;
					if (local.inCellPicture) cell.inCellPicture = local.inCellPicture;
					else if (local.valueMetadata !== undefined) delete cell.inCellPicture;
				} else if (
					local?.cellMetadata !== undefined &&
					local.formula !== undefined &&
					cell.formula === local.formula &&
					local.dynamicArray === cell.dynamicArray &&
					local.legacyFormula === cell.legacyFormula &&
					jsonEqual(local.arrayRange, cell.arrayRange)
				) {
					// A recalculation changes a cached result, not the formula's metadata.
					cell.cellMetadata = local.cellMetadata;
				}
				putCell(sheet, at.row, at.col, cell);
			} else if (local && !isSpilledCell(local)) deleteCell(sheet, at.row, at.col);
			else return;
			touched.push({ sheet: index, row: at.row, col: at.col });
			ranges.push({ start: at, end: { ...at } });
			sheetsTouched.add(index);
		};
		if (full) {
			const stale: string[] = [];
			forEachCell(sheet, (cell, row, col) => {
				const address = formatAddress({ row, col });
				if (!isSpilledCell(cell) && !cells.has(address)) stale.push(address);
			});
			for (const address of [...cells.keys(), ...stale]) put(address);
		} else for (const address of part.cells) put(address);
	}
	if (naming) {
		const named =
			safely('tables', () => separateTables(workbook, { shared, keys })) ?? new Set<number>();
		for (const index of named) sheetsTouched.add(index);
		for (const [key, index] of indexOf) if (named.has(index)) viewed.add(key);
		followTables?.();
		// Formulas read tables by name, and none of the cells that do is among those that changed.
		if (tablesInFormulas(workbook) !== tablesBefore) structural = true;
	}
	for (const key of viewed) {
		const index = indexOf.get(key)!;
		if (
			safely('views', () =>
				applyViews(
					workbook.sheets[index]!,
					shares(shared, 'views') ? new PrefixStore(shared.parts.views, key) : undefined,
					keys.ids(key, 'tables'),
					unsent,
					(field) => refuse?.({ part: 'views', field }),
				),
			)
		)
			sheetsTouched.add(index);
	}
	const slicers =
		shares(shared, 'slicers') && (added.size > 0 || touches(dirty, 'slicers', 'tables', 'pivots'));
	if (slicers) {
		const sheetKeys = workbook.sheets.map((sheet) => keys.find(sheet, entries));
		for (const index of applySlicers(workbook, slicerHost(shared, keys, sheetKeys, refuse), unsent))
			sheetsTouched.add(index);
	}
	for (const [key, index] of indexOf) {
		const part = dirty.sheets.get(key);
		const lists = [...(part?.parts ?? []), ...(part?.unread ?? [])];
		const drawn = lists.some((list) => list === 'stack' || isDrawnList(list));
		const sheet = workbook.sheets[index]!;
		if (!sheet.carriedSheet && (dirty.all || part?.full || added.has(key) || slicers || drawn))
			if (drawingShareState.kit?.settle(sheet, stackHost(shared, keys, key)))
				sheetsTouched.add(index);
	}
	if (reports || slicers) followSharedReports(workbook);
	let namesChanged = false;
	if (completeList && (dirty.all || dirty.list || dirty.names || slicers)) {
		const names = safely('names', () => {
			const read = readNames(
				shared.names,
				(key) => indexOf.get(key),
				formulas,
				() => refuse?.({ part: 'names', field: 'entry' }),
			);
			read.push(...ownNames(workbook, listBefore, read));
			if (slicers) nameSlicerCaches(workbook, read);
			return read;
		});
		namesChanged = !!names && !jsonEqual(names, workbook.definedNames);
		if (names && namesChanged) workbook.definedNames = names;
	}
	const bookChanged =
		(dirty.all || dirty.book) &&
		shares(shared, 'settings') &&
		safely('book', () =>
			applyBook(
				shared.book,
				workbook,
				(field) => refuse?.({ part: 'book', field }),
				unsent?.has(workbook),
			),
		);
	if (
		(dirty.all || dirty.look || dirty.list || added.size) &&
		safely('look', () => applyLooks(shared, keys, workbook, entries, dirty.adopt, refuse))
	)
		// Colours and fonts are in what the views have drawn, and formulas read the calculation mode.
		structural = true;
	if (!structural && !sheetsTouched.size && !namesChanged && !bookChanged) return undefined;
	const change: ExternalChange = {
		label,
		structural,
		cells: touched,
		sheets: [...sheetsTouched],
	};
	const [only] = sheetsTouched;
	if (sheetsTouched.size === 1 && only !== undefined) change.sheet = only;
	if (!structural && ranges.length && ranges.length <= 1024) change.ranges = ranges;
	return change;
}

/** Theme, calculation, named styles...; an older room only has them noted. */
function applyLooks(
	shared: SharedWorkbook,
	keys: SheetKeys,
	workbook: Workbook,
	entries: SheetEntry[],
	adopt: boolean,
	refuse?: (value: LeftOutValue) => void,
): boolean {
	const host = lookHost(
		shared,
		workbook.sheets.map((sheet) => keys.find(sheet, entries)),
		new PictureBridge(workbook, shared.media, false),
		refuse,
	);
	const { kit } = drawingShareState;
	const named = kit?.applyNamedStyles(workbook, shared.styles, isCellStyle, adopt, host.refuse);
	if (shares(shared, 'look')) return !!kit?.applyLook(workbook, host, adopt) || !!named;
	if (adopt) kit?.noteLook(workbook, host);
	return !!named;
}

/** Excel finds a slicer cache by a defined name; one renamed here is not in the room's names yet. */
function nameSlicerCaches(workbook: Workbook, names: DefinedName[]): void {
	const known = new Set(
		names.flatMap(({ name, localSheet }) => (localSheet === undefined ? [name.toLowerCase()] : [])),
	);
	for (const { name } of [
		...(workbook.slicers?.caches ?? []),
		...(workbook.slicers?.timelineCaches ?? []),
	])
		if (!known.has(name.toLowerCase())) names.push({ name, formula: '#N/A' });
}

/** Rebuilds the sheet list from the shared entries, keeping known sheet objects. */
function applyList(workbook: Workbook, keys: SheetKeys, entries: SheetEntry[]): boolean {
	if (!entries.length) return false; // A workbook keeps at least one sheet.
	const byKey = new Map<string, Worksheet>();
	for (const sheet of workbook.sheets) {
		const key = keys.find(sheet, entries);
		if (key !== undefined && !byKey.has(key)) byKey.set(key, sheet);
	}
	const active = workbook.sheets[workbook.activeSheet];
	keys.keepOnly(new Set(entries.map((entry) => entry.key)));
	let changed = entries.length !== workbook.sheets.length;
	const next = entries.map((entry, index) => {
		const known = byKey.get(entry.key);
		if (known && known.sheetId !== entry.sheetId)
			moveAddedSheetBinding(workbook, known, entry.sheetId);
		const sheet =
			known ?? keys.restore(entry, workbook) ?? createWorksheet(entry.name, entry.sheetId);
		keys.remember(sheet, entry.key);
		if (
			workbook.sheets[index] !== sheet ||
			sheet.name !== entry.name ||
			sheet.state !== entry.state ||
			sheet.sheetId !== entry.sheetId
		)
			changed = true;
		sheet.name = entry.name;
		sheet.sheetId = entry.sheetId;
		sheet.state = entry.state;
		if (entry.tabColor) sheet.tabColor = entry.tabColor;
		else delete sheet.tabColor;
		if (entry.defaultRowHeight !== undefined) sheet.defaultRowHeight = entry.defaultRowHeight;
		if (entry.defaultColWidth !== undefined) sheet.defaultColWidth = entry.defaultColWidth;
		else delete sheet.defaultColWidth;
		if (entry.threadedCommentsXml !== undefined)
			sheet.threadedCommentsXml = entry.threadedCommentsXml;
		else delete sheet.threadedCommentsXml;
		return sheet;
	});
	workbook.sheets.splice(0, workbook.sheets.length, ...next);
	const kept = active ? next.indexOf(active) : -1;
	workbook.activeSheet = kept >= 0 ? kept : Math.min(workbook.activeSheet, next.length - 1);
	return changed;
}
