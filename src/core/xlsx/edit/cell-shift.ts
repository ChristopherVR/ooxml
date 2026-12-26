import { type CellRange, MAX_COL, normalizeRange, rangesIntersect } from '../address';
import { hasFilterCriteria } from '../filter-menu';
import { intersectsPivot } from '../pivot/regions';
import type { Worksheet } from '../model';
import { assertInsertFits } from './insert-guard';
import { type EditContext, isWholeColumns, isWholeRows, sheetAt } from './context';
import { type AxisShift, cellRange } from './range-math';
import { bandZone, crossesBand, tableReach, tornByBand, widenBandForTables } from './band-guards';
import type { Band } from './shift-sheet';
import {
	applyBandShift,
	assertBandIntact,
	FILTERED_RANGE_ERROR,
	isFilteredTable,
	refusesFilterShift,
} from './shift-band';
import { deleteColumns, deleteRows, deleteRowSpan, insertColumns, insertRows } from './structure';
import { emptiedTableBodies } from './table-body-delete';
import { sweepingSlicers } from '../slicer/kept';
import { clearHyperlinks } from './clipboard-links';
import { clearRow } from './table-rows';
import type { EditScope } from './history';

type Direction = 'down' | 'right' | 'up' | 'left';

/** The shift and band an insert or delete of cells over `r` stands for. */
function bandOf(r: CellRange, direction: Direction): { shift: AxisShift; band: Band } {
	const vertical = direction === 'down' || direction === 'up';
	const insert = direction === 'down' || direction === 'right';
	const size = vertical ? r.end.row - r.start.row + 1 : r.end.col - r.start.col + 1;
	return {
		shift: {
			axis: vertical ? 'row' : 'col',
			at: vertical ? r.start.row : r.start.col,
			count: insert ? size : -size,
		},
		band: vertical ? { lo: r.start.col, hi: r.end.col } : { lo: r.start.row, hi: r.end.row },
	};
}

interface RowDeleteSpan {
	at: number;
	count: number;
}

const wholeRowsAt = (at: number, count: number): CellRange =>
	cellRange(at, 0, at + count - 1, MAX_COL);

// Each disjoint span rewrites workbook references. Bound that work before changing any rows.
const MAX_FILTER_DELETE_SPANS = 128;

/**
 * With active criteria in the filter of the worksheet or of a table Excel turns every Shift Up of the
 * sheet into a delete of whole rows, wherever the selection is and whatever else the rows hold: the
 * visible rows of the selection, or all of them when none is visible (`excel-filter-shift-up.json`,
 * `excel-filter-shift-up-objects.json`). It refuses cells that reach a filtered table, and cells
 * above the header over only some of the filter's columns. Undefined when no criteria are active.
 */
function filteredUpDeleteSpans(
	sheet: Worksheet,
	range: CellRange,
	direction: Direction,
): RowDeleteSpan[] | 'refused' | undefined {
	if (direction !== 'up') return undefined;
	const filter = sheet.autoFilter;
	const tables = sheet.tables.filter(isFilteredTable);
	if (!tables.length && !filter?.columns?.some(hasFilterCriteria)) return undefined;
	const { shift, band } = bandOf(range, direction);
	const zone = bandZone(shift, band);
	if (!isWholeRows(range) && tables.some((table) => rangesIntersect(table.range, zone)))
		return 'refused';
	const { row: first } = range.start;
	const { row: last } = range.end;
	const hidden: number[] = [];
	for (const [row, info] of sheet.rowInfo)
		if (row >= first && row <= last && info.hidden) hidden.push(row);
	const none = hidden.length === last - first + 1;
	const spans = visibleRowSpans(first, last, none ? [] : hidden);
	const cuts =
		!!filter &&
		spans.some(({ at, count }) => at + count <= filter.range.start.row) &&
		crossesBand(shift, band)(filter.range);
	return cuts ? 'refused' : spans;
}

function visibleRowSpans(first: number, last: number, hidden: number[]): RowDeleteSpan[] {
	const spans: RowDeleteSpan[] = [];
	let at = first;
	for (const row of hidden.sort((a, b) => a - b)) {
		if (row > at) spans.push({ at, count: row - at });
		at = row + 1;
	}
	if (at <= last) spans.push({ at, count: last - at + 1 });
	return spans;
}

/** Excel shifts only visible rows of a mixed selection to the right of active filter criteria. */
function filteredLeftBands(
	sheet: Worksheet,
	range: CellRange,
	direction: Direction,
): Band[] | undefined {
	const filter = sheet.autoFilter;
	if (
		direction !== 'left' ||
		!filter ||
		range.start.row === range.end.row ||
		range.start.row <= filter.range.start.row ||
		range.end.row > filter.range.end.row
	)
		return undefined;
	const columns = filter.columns?.filter(hasFilterCriteria);
	if (
		!columns?.length ||
		columns.some(({ offset }) => filter.range.start.col + offset >= range.start.col)
	)
		return undefined;
	const zone = bandZone(bandOf(range, direction).shift, { lo: range.start.row, hi: range.end.row });
	if (
		sheet.tables.some((table) => rangesIntersect(table.range, zone)) ||
		intersectsPivot(sheet, zone)
	)
		return undefined;
	const hidden: number[] = [];
	for (const [row, info] of sheet.rowInfo) {
		if (row < range.start.row || row > range.end.row || !info.hidden) continue;
		if (!info.filteredOut) return undefined;
		hidden.push(row);
	}
	const height = range.end.row - range.start.row + 1;
	// If no selected rows are visible, Excel applies the explicit selection instead.
	if (hidden.length === 0 || hidden.length === height) return undefined;
	return visibleRowSpans(range.start.row, range.end.row, hidden).map(({ at, count }) => ({
		lo: at,
		hi: at + count - 1,
	}));
}

function deleteFilteredRows(
	ctx: EditContext,
	s: number,
	sheet: Worksheet,
	spans: readonly RowDeleteSpan[],
): void {
	const first = spans[0];
	if (!first) return;
	// Every span before the first change: a PivotTable, an array formula or the header of a table in
	// one refuses them all.
	for (const { at, count } of spans) {
		const shift: AxisShift = { axis: 'row', at, count: -count };
		assertInsertFits(sheet, shift);
		emptiedTableBodies(sheet, shift);
		ctx.arrays?.requireShift(s, shift);
	}
	if (spans.length === 1) return deleteRows(ctx, s, first.at, first.count);
	if (spans.length > MAX_FILTER_DELETE_SPANS)
		throw new Error(
			'Too many visible row groups to delete together. Select a smaller range and try again.',
		);
	// One edit and one undo; retain other sheets' rewritten references as well as the changed sheet.
	ctx.run(
		'Delete visible rows',
		'structure',
		[
			{ kind: 'refs' },
			{ kind: 'sheet', sheet: s },
			...(ctx.workbook.slicers ? [{ kind: 'meta' as const }] : []),
		],
		() =>
			sweepingSlicers(ctx.workbook, () => {
				for (let i = spans.length - 1; i >= 0; i--) {
					const { at, count } = spans[i]!;
					deleteRowSpan(ctx, sheet, { axis: 'row', at, count: -count });
				}
			}),
		{ sheet: s, structural: true },
	);
}

/**
 * Whether inserting or deleting the cells of `range` would unmerge a merged range the band cuts.
 * Excel asks "This operation will cause some merged cells to unmerge" before it does; a host
 * confirms first. Whole rows and columns never unmerge through this path.
 */
export function bandShiftUnmerges(
	sheet: Worksheet,
	range: CellRange,
	direction: Direction,
): boolean {
	const r = normalizeRange(range);
	if (
		((direction === 'down' || direction === 'up') && isWholeRows(r)) ||
		filteredUpDeleteSpans(sheet, r, direction)
	)
		return false;
	if ((direction === 'right' || direction === 'left') && isWholeColumns(r)) return false;
	const { shift, band: raw } = bandOf(r, direction);
	const visible = filteredLeftBands(sheet, r, direction);
	if (visible) return visible.some((band) => sheet.merges.some(tornByBand(shift, band)));
	const band = widenBandForTables(sheet, shift, raw);
	const torn = tornByBand(shift, band);
	return sheet.merges.some(torn);
}

/**
 * How many whole rows deleting the cells of `range` and shifting up takes from the sheet because a
 * filter is active, 0 when only those cells go. Excel asks before it does; a host confirms first.
 */
export function shiftUpDeletesRows(sheet: Worksheet, range: CellRange): number {
	const r = normalizeRange(range);
	const spans = isWholeRows(r) ? undefined : filteredUpDeleteSpans(sheet, r, 'up');
	return Array.isArray(spans) ? spans.reduce((sum, { count }) => sum + count, 0) : 0;
}

/**
 * Whether Excel would carry out inserting or deleting the cells of `range` (it refuses when a
 * table the band reaches cannot move whole or the sheet AutoFilter blocks the shift). A host
 * checks this before it asks about unmerging.
 */
export function bandShiftAllowed(
	sheet: Worksheet,
	range: CellRange,
	direction: Direction,
): boolean {
	const r = normalizeRange(range);
	if ((direction === 'down' || direction === 'up') && isWholeRows(r)) return true;
	const rows = filteredUpDeleteSpans(sheet, r, direction);
	if (rows === 'refused') return false;
	if (rows?.some(({ at, count }) => intersectsPivot(sheet, wholeRowsAt(at, count)))) return false;
	const filtered = rows ?? filteredLeftBands(sheet, r, direction);
	if (filtered) return filtered.length <= MAX_FILTER_DELETE_SPANS;
	if ((direction === 'right' || direction === 'left') && isWholeColumns(r)) return true;
	const { shift, band } = bandOf(r, direction);
	const widened = widenBandForTables(sheet, shift, band);
	return (
		!refusesFilterShift(sheet, shift, widened) &&
		!sheet.tables.some((t) => tableReach(t, shift, widened) === 'refused')
	);
}

/** Deleting exactly the body of a table leaves one empty data row. Keep its
 * formatting and validation, and shift the totals and following cells only
 * by the number of rows actually removed. */
function emptiedTableRow(sheet: Worksheet, shift: AxisShift, band: Band): CellRange | undefined {
	if (shift.axis !== 'row' || shift.count >= 0) return undefined;
	for (const { range, headerRow, totalsRow } of sheet.tables) {
		if (band.lo !== range.start.col || band.hi !== range.end.col) continue;
		if (
			shift.at !== range.start.row + Number(headerRow) ||
			shift.at - shift.count - 1 !== range.end.row - Number(totalsRow)
		)
			continue;
		return {
			start: { row: shift.at, col: band.lo },
			end: { row: shift.at, col: band.hi },
		};
	}
	return undefined;
}

/** Runs one atomic cell-band edit after checking the ranges that must move together. */
function shiftBand(ctx: EditContext, s: number, range: CellRange, direction: Direction): void {
	const sheet = sheetAt(ctx.workbook, s);
	const r = normalizeRange(range);
	const insert = direction === 'down' || direction === 'right';
	const { shift, band: raw } = bandOf(r, direction);
	const band = widenBandForTables(sheet, shift, raw);
	assertBandIntact(sheet, shift, band);
	assertInsertFits(sheet, shift, band);
	const blank = emptiedTableRow(sheet, shift, band);
	const actual = blank ? { ...shift, at: shift.at + 1, count: shift.count + 1 } : shift;
	const scopes: EditScope[] = actual.count
		? [{ kind: 'shift', sheet: s, shift: actual, band }]
		: [{ kind: 'parts', sheet: s, parts: ['hyperlinks', 'comments'] }];
	if (blank) scopes.push({ kind: 'cells', sheet: s, ranges: [blank] });
	if (ctx.workbook.slicers) scopes.push({ kind: 'meta' });
	ctx.run(
		`${insert ? 'Insert' : 'Delete'} cells`,
		'structure',
		scopes,
		() =>
			sweepingSlicers(ctx.workbook, () => {
				if (actual.count) applyBandShift(ctx.workbook, sheet, actual, band);
				if (blank) {
					clearRow(sheet, blank.start.row, band.lo, band.hi);
					clearHyperlinks(sheet, blank);
					sheet.comments = sheet.comments.filter(
						({ address }) =>
							address.row !== blank.start.row || address.col < band.lo || address.col > band.hi,
					);
				}
			}),
		{ sheet: s, ranges: [r], structural: true },
	);
}

function deleteVisibleLeftBands(
	ctx: EditContext,
	s: number,
	sheet: Worksheet,
	range: CellRange,
	bands: Band[],
): void {
	if (bands.length > MAX_FILTER_DELETE_SPANS)
		throw new Error(
			'Too many visible row groups to delete together. Select a smaller range and try again.',
		);
	const { shift } = bandOf(range, 'left');
	for (const band of bands) ctx.arrays?.requireShift(s, shift, band);
	ctx.run(
		'Delete visible cells',
		'structure',
		[
			{ kind: 'refs' },
			{ kind: 'sheet', sheet: s },
			...(ctx.workbook.slicers ? [{ kind: 'meta' as const }] : []),
		],
		() =>
			sweepingSlicers(ctx.workbook, () => {
				for (const band of bands) applyBandShift(ctx.workbook, sheet, shift, band);
			}),
		{ sheet: s, ranges: [range], structural: true },
	);
}

/**
 * Inserts blank cells over `range`, pushing the cells below (or to the right) along. A range
 * spanning whole rows or columns is a row or column insert. References lying entirely inside the
 * moved band follow the cells; formulas and names crossing the band edge stay as written, while
 * conditional-format and validation ranges split and merged ranges are unmerged
 * (`shiftSheetContent`), as in Excel.
 */
export function insertCellsShift(
	ctx: EditContext,
	s: number,
	range: CellRange,
	direction: 'down' | 'right',
): void {
	const r = normalizeRange(range);
	if (direction === 'down' && isWholeRows(r))
		return insertRows(ctx, s, r.start.row, r.end.row - r.start.row + 1);
	if (direction === 'right' && isWholeColumns(r))
		return insertColumns(ctx, s, r.start.col, r.end.col - r.start.col + 1);
	shiftBand(ctx, s, r, direction);
}

/** Deletes the cells of `range`, pulling the cells below (or to the right) in. */
export function deleteCellsShift(
	ctx: EditContext,
	s: number,
	range: CellRange,
	direction: 'up' | 'left',
): void {
	const r = normalizeRange(range);
	if (direction === 'up') {
		const sheet = sheetAt(ctx.workbook, s);
		const filtered = filteredUpDeleteSpans(sheet, r, direction);
		if (filtered === 'refused') throw new Error(FILTERED_RANGE_ERROR);
		if (filtered) return deleteFilteredRows(ctx, s, sheet, filtered);
		if (isWholeRows(r)) return deleteRows(ctx, s, r.start.row, r.end.row - r.start.row + 1);
	}
	if (direction === 'left') {
		if (isWholeColumns(r)) return deleteColumns(ctx, s, r.start.col, r.end.col - r.start.col + 1);
		const sheet = sheetAt(ctx.workbook, s);
		const bands = filteredLeftBands(sheet, r, direction);
		if (bands) return deleteVisibleLeftBands(ctx, s, sheet, r, bands);
	}
	shiftBand(ctx, s, r, direction);
}
