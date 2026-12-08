import { type CellRange, normalizeRange, rangesIntersect } from '../address';
import { hasFilterCriteria } from '../filter-menu';
import { removeFilterDatabaseName } from '../filter-rows';
import type { Worksheet } from '../model';
import { shiftFormulaInBand } from './band-formulas';
import { assertInsertFits } from './insert-guard';
import { type EditContext, isWholeColumns, isWholeRows, sheetAt } from './context';
import type { AxisShift } from './range-math';
import { capturePristine } from './band-rule-anchors';
import { rewriteFormulas } from './shift-formulas';
import { rebaseRulesForDeletion } from './shift-rule-anchors';
import {
	bandZone,
	crossesBand,
	insertsRightWithinFilterColumns,
	tableReach,
	tornByBand,
	widenBandForTables,
} from './band-guards';
import { type Band, shiftSheetContent } from './shift-sheet';
import { applyAxisShift, deleteColumns, deleteRows, insertColumns, insertRows } from './structure';
import { sweepingSlicers } from '../slicer/kept';

/** Whether a cell band is blocked by a worksheet or table filter. */
function refusesFilterShift(sheet: Worksheet, shift: AxisShift, band: Band): boolean {
	// Unlike worksheet AutoFilter, a filtered table only blocks a vertical band that reaches it.
	if (shift.axis === 'row' && sheet.tables.length) {
		const zone = bandZone(shift, band);
		if (
			sheet.tables.some(
				(table) =>
					table.headerRow &&
					rangesIntersect(table.range, zone) &&
					table.columns.some((column) => column.filter || column.hasOpaqueFilterCriteria),
			)
		)
			return true;
	}
	const filter = sheet.autoFilter;
	if (!filter) return false;
	// Excel refuses Insert Cells anywhere on the sheet while criteria are active,
	// including when every row matches. Whole-axis inserts bypass this check.
	if (shift.count > 0 && filter.columns?.some(hasFilterCriteria)) return true;
	if (shift.axis === 'col') {
		if (shift.count < 0) return false;
		// To the left of, or at, the first filter column, a right shift may move the filter,
		// but only when it moves all its rows together. Bands outside the filter remain free.
		if (shift.at <= filter.range.start.col) return crossesBand(shift, band)(filter.range);
		return (
			band.lo === filter.range.start.row && insertsRightWithinFilterColumns(shift, filter.range)
		);
	}
	// Inserting at or above the header, or deleting cells strictly above it, must move
	// every filter column together. A delete touching the header follows a different rule.
	const header = filter.range.start.row;
	const movesHeader = shift.count > 0 ? shift.at <= header : shift.at - shift.count <= header;
	return movesHeader && crossesBand(shift, band)(filter.range);
}

/** Enforces Excel's table and AutoFilter restrictions before mutating the sheet. */
function assertBandIntact(sheet: Worksheet, shift: AxisShift, band: Band): void {
	if (refusesFilterShift(sheet, shift, band))
		throw new Error(
			'Cannot shift cells: this would change a filtered range. Remove AutoFilters first.',
		);
	if (sheet.tables.some((t) => tableReach(t, shift, band) === 'refused'))
		throw new Error('Cannot shift cells: a table would be split.');
}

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

// Each disjoint span rewrites workbook references. Bound that work before changing any rows.
const MAX_FILTER_DELETE_SPANS = 128;

/**
 * An active worksheet filter can turn a partial-width Shift Up into a whole-row delete,
 * including outside the filtered columns. The header and body have separate visibility rules.
 */
function filteredUpDeleteSpans(
	sheet: Worksheet,
	range: CellRange,
	direction: Direction,
): RowDeleteSpan[] | undefined {
	const filter = sheet.autoFilter;
	if (direction !== 'up' || !filter?.columns?.some(hasFilterCriteria)) return undefined;
	const { row: first } = range.start;
	const { row: last } = range.end;
	const header = filter.range.start.row;
	const cutsHeader = first <= header && header <= last;
	const insideBody = header < first && last <= filter.range.end.row;
	if (
		(!cutsHeader && !insideBody) ||
		(cutsHeader && first !== last && sheet.rowInfo.get(header)?.hidden)
	)
		return undefined;
	const overlaps = (target: CellRange) => target.start.row <= last && target.end.row >= first;
	if (
		sheet.tables.some((table) => overlaps(table.range)) ||
		sheet.pivotTables?.some((pivot) => overlaps(pivot.location))
	)
		return undefined;
	if (first === last) return [{ at: first, count: 1 }];

	const hidden: number[] = [];
	for (const [row, info] of sheet.rowInfo) {
		if (row < first || row > last || !info.hidden) continue;
		if (insideBody && (!info.filteredOut || info.manuallyHidden)) return undefined;
		hidden.push(row);
	}
	// A fully hidden body selection is not the same as a mixed visible selection.
	if (insideBody && hidden.length === last - first + 1) return undefined;
	return visibleRowSpans(first, last, hidden);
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
		sheet.pivotTables?.some((pivot) => rangesIntersect(pivot.location, zone))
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
					applyAxisShift(ctx, sheet, { axis: 'row', at, count: -count });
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
	const filtered =
		filteredUpDeleteSpans(sheet, r, direction) ?? filteredLeftBands(sheet, r, direction);
	if (filtered) return filtered.length <= MAX_FILTER_DELETE_SPANS;
	if ((direction === 'right' || direction === 'left') && isWholeColumns(r)) return true;
	const { shift, band } = bandOf(r, direction);
	const widened = widenBandForTables(sheet, shift, band);
	return (
		!refusesFilterShift(sheet, shift, widened) &&
		!sheet.tables.some((t) => tableReach(t, shift, widened) === 'refused')
	);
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
	ctx.run(
		`${insert ? 'Insert' : 'Delete'} cells`,
		'structure',
		// See `shiftAxis` in structure.ts: slicers the shift leaves without a column go too.
		[
			{ kind: 'shift', sheet: s, shift, band },
			...(ctx.workbook.slicers ? [{ kind: 'meta' as const }] : []),
		],
		() => sweepingSlicers(ctx.workbook, () => applyBandShift(ctx, s, sheet, shift, band)),
		{ sheet: s, ranges: [r], structural: true },
	);
}

function applyBandShift(
	ctx: EditContext,
	s: number,
	sheet: Worksheet,
	shift: AxisShift,
	band: Band,
): void {
	rebaseRulesForDeletion(sheet, shift, band);
	const pristine = capturePristine(sheet, shift, band);
	rewriteFormulas(ctx.workbook, (formula, formulaSheet) =>
		shiftFormulaInBand(formula, formulaSheet, sheet.name, shift, band),
	);
	if (shiftSheetContent(sheet, shift, band, pristine)) removeFilterDatabaseName(ctx.workbook, s);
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
				for (const band of bands) applyBandShift(ctx, s, sheet, shift, band);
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
		if (isWholeRows(r)) return deleteRows(ctx, s, r.start.row, r.end.row - r.start.row + 1);
		const sheet = sheetAt(ctx.workbook, s);
		const filtered = filteredUpDeleteSpans(sheet, r, direction);
		if (filtered) return deleteFilteredRows(ctx, s, sheet, filtered);
	}
	if (direction === 'left') {
		if (isWholeColumns(r)) return deleteColumns(ctx, s, r.start.col, r.end.col - r.start.col + 1);
		const sheet = sheetAt(ctx.workbook, s);
		const bands = filteredLeftBands(sheet, r, direction);
		if (bands) return deleteVisibleLeftBands(ctx, s, sheet, r, bands);
	}
	shiftBand(ctx, s, r, direction);
}
