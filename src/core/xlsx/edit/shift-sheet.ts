import type { CellRange } from '../address';
import { putCell } from '../cells';
import { clearFilteredRows } from '../filter-rows';
import type { Cell, DrawingAnchor, Table, TableColumn, Worksheet } from '../model';
import { normalizeColumns } from './columns';
import { assertInsertFits } from './insert-guard';
import { shiftDataTables } from './shift-data-tables';
import { shiftScenarios } from './shift-scenarios';
import { shiftPreservedXml } from './shift-preserved';
import {
	type AxisShift,
	shiftIndex,
	shiftIndexClamped,
	shiftRange,
	shiftRangeInBand,
	shiftSpan,
	splitRangeInBand,
} from './range-math';
import { shiftSortStates } from './shift-sort-states';
import { crossesBand, tornByBand } from './band-guards';
import { rebaseFormatInBand, rebaseValidationInBand } from './band-rule-anchors';

/** Limits a shift to the cells between `lo` and `hi` on the other axis (insert/delete cells). */
export interface Band {
	lo: number;
	hi: number;
}

/**
 * Moves everything positioned on a sheet for a row or column insert/delete: cells, merges,
 * conditional-format and validation ranges, hyperlinks, comments, tables, drawing anchors, row and
 * column formats, the auto-filter, the freeze pane, the print area, the ignored errors, and the page
 * breaks, sparklines, x14 extensions, edit ranges, cell watches and smart tags kept as XML. Formulas
 * are rewritten separately (they live on every sheet).
 */
export function shiftSheetContent(sheet: Worksheet, shift: AxisShift, band?: Band): void {
	assertInsertFits(sheet, shift, band);
	const moveRange = (range: CellRange): CellRange | undefined =>
		band ? shiftRangeInBand(range, shift, band.lo, band.hi) : shiftRange(range, shift);
	// A conditional format or validation range crossing the band's edge splits: the part inside
	// the band moves, the rest stays.
	const cut = band ? crossesBand(shift, band) : () => false;
	const moveRanges = (range: CellRange): CellRange[] =>
		band ? splitRangeInBand(range, shift, band.lo, band.hi) : toList(shiftRange(range, shift));
	// Excel lists the ranges a shift splits along its axis after the ones it leaves whole.
	const moveAll = (ranges: CellRange[]): CellRange[] => {
		const other = shift.axis === 'row' ? 'col' : 'row';
		const splits = (r: CellRange): boolean =>
			!!band &&
			r.start[shift.axis] < shift.at &&
			r.end[shift.axis] >= shift.at &&
			r.end[other] >= band.lo &&
			r.start[other] <= band.hi;
		return [
			...ranges.filter((r) => !splits(r)).flatMap(moveRanges),
			...ranges.filter(splits).flatMap(moveRanges),
		];
	};
	// A band shift moves a sort state the band covers whole (its header row included, which the
	// state does not name: the row above its first row is taken for it).
	if (band) {
		const other = shift.axis === 'row' ? 'col' : 'row';
		shiftSortStates(
			sheet,
			(range) => shiftRange(range, shift),
			(range) => {
				const first = range.start[other] - (other === 'row' && range.start.row > 0 ? 1 : 0);
				return first >= band.lo && range.end[other] <= band.hi;
			},
		);
	} else shiftSortStates(sheet, moveRange);
	shiftCells(sheet, shift, band, moveRange);
	// Excel unmerges (after asking) a merged range crossing the band's edge.
	const torn = band ? tornByBand(shift, band) : () => false;
	sheet.merges = sheet.merges
		.filter((m) => !torn(m))
		.map(moveRange)
		.filter((m): m is CellRange => !!m && (m.start.row !== m.end.row || m.start.col !== m.end.col));
	sheet.conditionalFormats = sheet.conditionalFormats
		.map((cf) => {
			const ranges = moveAll(cf.ranges);
			return band && ranges.length && (cf.ranges.length > 1 || cf.ranges.some(cut))
				? rebaseFormatInBand(cf, ranges, shift, band)
				: { ...cf, ranges };
		})
		.filter((cf) => cf.ranges.length > 0);
	sheet.dataValidations = sheet.dataValidations
		.map((dv) => {
			const ranges = moveAll(dv.ranges);
			return band && ranges.length && (dv.ranges.length > 1 || dv.ranges.some(cut))
				? rebaseValidationInBand(dv, ranges, shift, band)
				: { ...dv, ranges };
		})
		.filter((dv) => dv.ranges.length > 0);
	// The Error Checking rules switched off for ranges move with their cells.
	if (sheet.ignoredErrors) {
		const moved = sheet.ignoredErrors
			.map((rule) => ({
				...rule,
				ranges: rule.ranges.map(moveRange).filter((r): r is CellRange => !!r),
			}))
			.filter((rule) => rule.ranges.length > 0);
		if (moved.length) sheet.ignoredErrors = moved;
		else delete sheet.ignoredErrors;
	}
	sheet.hyperlinks = sheet.hyperlinks.flatMap((h) => {
		const range = moveRange(h.range);
		return range ? [{ ...h, range }] : [];
	});
	sheet.comments = sheet.comments.flatMap((c) => {
		const range = moveRange({ start: c.address, end: c.address });
		return range ? [{ ...c, address: range.start }] : [];
	});
	sheet.tables = sheet.tables.flatMap((t) => shiftTable(sheet, t, shift, moveRange));
	shiftDataTables(sheet, moveRange);
	shiftScenarios(sheet, moveRange);
	for (const pivot of sheet.pivotTables ?? []) {
		const location = moveRange(pivot.location);
		if (location) {
			pivot.location = location;
			pivot.dirty = true;
		}
	}
	for (const drawing of sheet.drawings) {
		shiftAnchor(drawing.anchor, shift, band);
		if (drawing.kind === 'formControl' && drawing.legacyAnchor)
			shiftAnchor(drawing.legacyAnchor, shift, band);
	}
	if (!band) shiftAxisFormats(sheet, shift);
	if (sheet.autoFilter) {
		const old = sheet.autoFilter.range;
		const range = moveRange(old);
		if (!range) {
			delete sheet.autoFilter;
			clearFilteredRows(sheet);
		} else {
			const filter = { ...sheet.autoFilter, range };
			if (shift.axis === 'col' && filter.columns)
				filter.columns = filter.columns.flatMap((fc) => {
					const abs = shiftIndex(old.start.col + fc.offset, shift);
					return abs === undefined ? [] : [{ ...fc, offset: abs - range.start.col }];
				});
			sheet.autoFilter = filter;
		}
	}
	if (!band) shiftFreeze(sheet, shift);
	const printArea = sheet.pageSetup?.printArea;
	if (sheet.pageSetup && printArea) {
		const moved = moveRange(printArea);
		if (moved) sheet.pageSetup.printArea = moved;
		else delete sheet.pageSetup.printArea;
	}
	shiftPreservedXml(sheet, shift, moveRange, !!band, moveRanges);
}

const toList = (range: CellRange | undefined): CellRange[] => (range ? [range] : []);

function shiftCells(
	sheet: Worksheet,
	shift: AxisShift,
	band: Band | undefined,
	moveRange: (range: CellRange) => CellRange | undefined,
): void {
	const old = sheet.rows;
	sheet.rows = new Map();
	for (const [row, cells] of old)
		for (const [col, cell] of cells) {
			const along = shift.axis === 'row' ? row : col;
			const across = shift.axis === 'row' ? col : row;
			const inBand = !band || (across >= band.lo && across <= band.hi);
			const moved = inBand ? shiftIndex(along, shift) : along;
			if (moved === undefined) continue;
			if (cell.arrayRange) {
				const range = moveRange(cell.arrayRange);
				if (range) cell.arrayRange = range;
				else delete cell.arrayRange;
			}
			if (shift.axis === 'row') putCell(sheet, moved, col, cell);
			else putCell(sheet, row, moved, cell);
		}
}

function uniqueColumnName(columns: TableColumn[]): string {
	const taken = new Set(columns.map((c) => c.name.toLowerCase()));
	for (let n = 1; ; n++) if (!taken.has(`column${n}`)) return `Column${n}`;
}

function shiftTable(
	sheet: Worksheet,
	table: Table,
	shift: AxisShift,
	moveRange: (range: CellRange) => CellRange | undefined,
): Table[] {
	const old = table.range;
	const range = moveRange(old);
	if (!range) return [];
	const next: Table = { ...table, range, columns: [...table.columns] };
	// Deleting the totals row's own row (or its cells across the table) turns the totals row off.
	// Keeping it made the last data row the totals row, and the next save wrote the totals
	// formulas over that row's values. A custom total lived in the deleted cells, so it goes too.
	const totalsCells = { start: { row: old.end.row, col: old.start.col }, end: old.end };
	if (table.totalsRow && shift.axis === 'row' && shift.count < 0 && !moveRange(totalsCells)) {
		next.totalsRow = false;
		next.columns = next.columns.map((column) => {
			if (column.totalsRowFunction !== 'custom') return column;
			const { totalsRowFunction: _custom, ...rest } = column;
			return rest;
		});
	}
	const widened = range.end.col - range.start.col !== old.end.col - old.start.col;
	if (shift.axis === 'col' && widened) {
		if (shift.count > 0) {
			const offset = shift.at - old.start.col;
			for (let i = 0; i < shift.count; i++) {
				const column: TableColumn = { name: uniqueColumnName(next.columns) };
				next.columns.splice(offset + i, 0, column);
				if (next.headerRow) {
					const cell: Cell = { value: column.name };
					putCell(sheet, range.start.row, shift.at + i, cell);
				}
			}
		} else {
			next.columns = next.columns.filter(
				(_c, i) => shiftIndex(old.start.col + i, shift) !== undefined,
			);
		}
	}
	return [next];
}

function shiftAnchor(anchor: DrawingAnchor, shift: AxisShift, band: Band | undefined): void {
	const key = shift.axis === 'row' ? 'row' : 'col';
	const other = shift.axis === 'row' ? 'col' : 'row';
	if (band && (anchor.from[other] < band.lo || anchor.from[other] > band.hi)) return;
	const from = anchor.from[key];
	const movedFrom = shiftIndexClamped(from, shift);
	if (shiftIndex(from, shift) === undefined)
		anchor.from[key === 'row' ? 'rowOffset' : 'colOffset'] = 0;
	anchor.from[key] = movedFrom;
	if (anchor.to) {
		const to = anchor.to[key];
		const moved = shiftIndex(to, shift);
		if (moved === undefined) {
			anchor.to[key] = Math.max(movedFrom, shiftIndexClamped(to, shift));
			anchor.to[key === 'row' ? 'rowOffset' : 'colOffset'] = 0;
		} else anchor.to[key] = moved;
	}
}

function shiftAxisFormats(sheet: Worksheet, shift: AxisShift): void {
	if (shift.axis === 'row') {
		const old = sheet.rowInfo;
		sheet.rowInfo = new Map();
		for (const [row, info] of old) {
			const moved = shiftIndex(row, shift);
			if (moved !== undefined) sheet.rowInfo.set(moved, info);
		}
		return;
	}
	sheet.columns = normalizeColumns(
		sheet.columns.flatMap((info) => {
			const span = shiftSpan(info.min, info.max, shift);
			return span ? [{ ...info, min: span.start, max: span.end }] : [];
		}),
	);
}

function shiftFreeze(sheet: Worksheet, shift: AxisShift): void {
	const freeze = sheet.view.freeze;
	if (!freeze) return;
	const key = shift.axis === 'row' ? 'rows' : 'cols';
	const frozen = freeze[key];
	if (shift.at >= frozen) return;
	const next =
		shift.count > 0 ? frozen + shift.count : frozen - Math.min(-shift.count, frozen - shift.at);
	sheet.view.freeze = { ...freeze, [key]: next };
}
