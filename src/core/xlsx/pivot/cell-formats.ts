import type { PivotTable } from '../model';
import type { PivotGrid } from './aggregate';
import { pivotMeasures } from './measures';
import { pivotValuesIndex } from './axes';

/**
 * The number format Excel gives each cell of the laid-out report (measured with its COM model
 * and the `s` styles it saves): every cell of the value body carries its data field's format,
 * subtotals, grand totals, blank intersections and blank rows included; labels and headers
 * keep theirs. `undefined` means the cell takes no format of its own.
 */
export function pivotCellFormats(
	pivot: PivotTable,
	grid: PivotGrid,
): (row: number, col: number) => string | undefined {
	const measures = pivotMeasures(pivot);
	if (!measures.some((measure) => measure.numberFormat)) return () => undefined;
	const first = grid.rowLabelColumns ?? 1;
	const onRows = pivotValuesIndex(pivot) >= 0;
	return (row, col) => {
		if (row < grid.firstDataRow || col < first) return undefined;
		const entry = onRows ? grid.rowEntries?.[row - grid.firstDataRow] : undefined;
		// With Values on rows Excel gives a blank row between groups the first measure's format.
		const measure = onRows
			? (entry?.measure ?? (entry?.type === 'blank' ? 0 : undefined))
			: (col - first) % measures.length;
		return measure === undefined ? undefined : measures[measure]?.numberFormat;
	};
}
