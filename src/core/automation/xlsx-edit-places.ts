import {
	columnIndex,
	MAX_COL,
	MAX_ROW,
	parseAddress,
	parseRange,
	type CellRange,
} from '../xlsx/address';
import { cellRange, shiftRange, type AxisShift } from '../xlsx/edit/range-math';
import type { Workbook } from '../xlsx/model';
import type { XlsxEdit } from './xlsx-edits';

/** Which cells a workbook edit concerns, and where they are after the edits that follow it. */

/** Cells an edit names, kept up to date as later edits move them. */
export interface NamedCells {
	sheet: number;
	ranges: CellRange[];
	/** The step already says what becomes of these cells: they are typed into, or emptied. */
	says?: 'typed' | 'emptied';
}

const EMPTIED = { says: 'emptied' } as const;
const rows = (from: number, count: number) => cellRange(from, 0, from + count - 1, MAX_COL);
const columns = (from: number, count: number) => cellRange(0, from, MAX_ROW, from + count - 1);

/** The rows or columns an edit moves, as the shift every other reference takes. */
export function shiftOf(edit: XlsxEdit): AxisShift | undefined {
	switch (edit.op) {
		case 'insertRows':
			return { axis: 'row', at: edit.row - 1, count: edit.count };
		case 'deleteRows':
			return { axis: 'row', at: edit.row - 1, count: -edit.count };
		case 'insertColumns':
			return { axis: 'col', at: columnIndex(String(edit.column)), count: edit.count };
		case 'deleteColumns':
			return { axis: 'col', at: columnIndex(String(edit.column)), count: -edit.count };
		default:
			return undefined;
	}
}

/** The cells an edit writes, formats, clears or adds, once it is applied. */
export function namedBy(edit: XlsxEdit, workbook: Workbook): NamedCells | undefined {
	const shift = shiftOf(edit);
	if (shift && 'sheet' in edit && edit.sheet !== undefined) {
		// What was deleted is gone: the row or column now in its place shows where it was.
		const count = Math.max(1, shift.count);
		const band = shift.axis === 'row' ? rows(shift.at, count) : columns(shift.at, count);
		return { sheet: edit.sheet, ranges: [band] };
	}
	switch (edit.op) {
		case 'setCells':
			return {
				says: 'typed',
				sheet: edit.sheet,
				ranges: edit.cells.flatMap((cell) => {
					const at = parseAddress(cell.address);
					return at ? [cellRange(at.row, at.col)] : [];
				}),
			};
		case 'clear':
		case 'format':
		case 'merge':
		case 'unmerge': {
			const range = parseRange(String(edit.range));
			return range && { sheet: edit.sheet, ranges: [range], ...(atRisk(edit) && EMPTIED) };
		}
		case 'renameSheet':
			return { sheet: edit.sheet, ranges: [cellRange(0, 0)] };
		case 'addSheet':
			return { sheet: workbook.activeSheet, ranges: [cellRange(0, 0)] };
		default:
			return undefined;
	}
}

/** Moves the cells earlier edits named the way `edit` moves them. */
export function follow(
	named: NamedCells | undefined,
	edit: XlsxEdit,
	workbook: Workbook,
): NamedCells | undefined {
	if (!named) return undefined;
	if (edit.op === 'addSheet')
		return named.sheet >= workbook.activeSheet ? { ...named, sheet: named.sheet + 1 } : named;
	if (edit.op === 'deleteSheet') {
		if (named.sheet === edit.sheet) return undefined;
		return named.sheet > edit.sheet ? { ...named, sheet: named.sheet - 1 } : named;
	}
	const shift = shiftOf(edit);
	if (!shift || !('sheet' in edit) || named.sheet !== edit.sheet) return named;
	return { ...named, ranges: named.ranges.flatMap((range) => shiftRange(range, shift) ?? []) };
}

/** The part of the sheet whose contents the edit may remove. */
export function atRisk(edit: XlsxEdit): CellRange | undefined {
	const shift = shiftOf(edit);
	if (shift && shift.count < 0)
		return shift.axis === 'row' ? rows(shift.at, -shift.count) : columns(shift.at, -shift.count);
	if (edit.op === 'deleteSheet') return cellRange(0, 0, MAX_ROW, MAX_COL);
	if (edit.op === 'merge') return parseRange(String(edit.range));
	if (edit.op === 'clear' && ['all', 'contents'].includes(edit.what ?? 'contents'))
		return parseRange(String(edit.range));
	return undefined;
}
