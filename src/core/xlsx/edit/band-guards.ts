// What Excel does with merged ranges and tables that a band shift (Insert cells, Delete cells)
// reaches only in part. Measured with `scripts/office/xlsx/record-xlsx-structural-shifts.ps1`
// (`__fixtures__/excel-structural-shifts.json`):
// - a merged range crossing the band's edge is unmerged (Excel asks first);
// - a table the shift reaches is moved only when the band spans exactly its columns (rows), or,
//   for a delete, lies inside them (the table then shrinks); anything else is refused.
import { MAX_COL, MAX_ROW, type CellRange, rangesIntersect } from '../address';
import type { Table } from '../model';
import { type AxisShift, cellRange, shiftRange } from './range-math';
import type { Band } from './shift-sheet';

/** The cells a band shift moves or removes, from the shift position on. */
export function bandZone(shift: AxisShift, band: Band): CellRange {
	return shift.axis === 'row'
		? cellRange(shift.at, band.lo, MAX_ROW, band.hi)
		: cellRange(band.lo, shift.at, band.hi, MAX_COL);
}

/** Whether `range` lies across the band's edge and reaches the cells the shift moves. */
export function tornByBand(shift: AxisShift, band: Band): (range: CellRange) => boolean {
	const zone = bandZone(shift, band);
	const other = shift.axis === 'row' ? 'col' : 'row';
	return (range) =>
		rangesIntersect(range, zone) && (range.start[other] < band.lo || range.end[other] > band.hi);
}

/** How a band shift treats a table it reaches. */
export type TableReach = 'clear' | 'whole' | 'inside' | 'refused';

export function tableReach(table: Table, shift: AxisShift, band: Band): TableReach {
	if (!rangesIntersect(table.range, bandZone(shift, band))) return 'clear';
	const other = shift.axis === 'row' ? 'col' : 'row';
	const { start, end } = table.range;
	if (band.lo === start[other] && band.hi === end[other]) return 'whole';
	// A delete starting within the table's data rows (columns); one starting above refuses.
	if (
		shift.count < 0 &&
		band.lo >= start[other] &&
		band.hi <= end[other] &&
		shift.at > start[shift.axis]
	)
		return 'inside';
	return 'refused';
}

/**
 * Moves ranges that belong to `table` (its own, and its sort state's) for a band shift: with the
 * band, or (a delete inside the table's columns) as a row or column delete would.
 */
export function tableMover(
	table: Table,
	shift: AxisShift,
	band: Band | undefined,
	moveRange: (range: CellRange) => CellRange | undefined,
): (range: CellRange) => CellRange | undefined {
	if (!band || tableReach(table, shift, band) !== 'inside') return moveRange;
	return (range) => shiftRange(range, shift);
}
