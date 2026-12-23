import type { LayoutTableRow } from './input';
import { gridPrefixSums } from './grid-sums';
import type { AutofitColumn } from './table-autofit-distribute';

interface Gap {
	start: number;
	span: number;
	widthPx: number;
}

/**
 * AutoFit gaps in Word 16 (table-autofit-gaps.test.ts). The last width for a given gap
 * competes with the widths of actual cells, but a gap cannot give an automatic column
 * a preferred width on its own. A gap spanning several preferred columns adds any
 * shortfall to the last one. Return spans still needing the merged cell calculation.
 */
export function applyRowGapWidths(
	rows: LayoutTableRow[],
	rowEnds: number[],
	columns: AutofitColumn[],
	ownCell: boolean[],
	hasMergedCells: boolean,
	/** The text width that percentage gaps are a share of (17.4.86); unknown for a nested table. */
	textWidthPx?: number,
): Gap[] {
	const gaps = new Map<string, Gap>();
	const share = (fraction: number | undefined) =>
		fraction === undefined || textWidthPx === undefined ? undefined : fraction * textWidthPx;
	for (const [index, row] of rows.entries()) {
		if (row.fixedGrid || (!row.gridBefore && !row.gridAfter)) continue;
		for (const [start, span, widthPx] of [
			[0, row.gridBefore ?? 0, row.widthBeforePx ?? share(row.widthBeforeFraction)],
			[rowEnds[index]!, row.gridAfter ?? 0, row.widthAfterPx ?? share(row.widthAfterFraction)],
		] as const) {
			if (!span || start + span > columns.length) continue;
			// One width that is no number would turn every column into one.
			if (widthPx === undefined || !Number.isFinite(widthPx) || widthPx < 0) continue;
			gaps.set(`${start}:${span}`, { start, span, widthPx });
		}
	}
	if (!gaps.size) return [];
	// Word drops a leading or trailing gap shared by every row. A zero preference
	// keeps it out of the extra space in a wider table.
	if (!hasMergedCells)
		columns.forEach((column, index) => {
			if (!ownCell[index]) column.preferredPx = 0;
		});
	// Measure every gap against the original cells, even when different gaps overlap.
	const widths = gridPrefixSums(columns.map((column) => column.preferredPx ?? 0));
	const fixed = gridPrefixSums(columns.map((column) => Number(column.preferredPx !== undefined)));
	const occupied = gridPrefixSums(ownCell.map(Number));
	const merged: Gap[] = [];
	for (const gap of gaps.values()) {
		const { start, span, widthPx } = gap;
		const end = start + span;
		const last = columns[end - 1]!;
		if (occupied[end] === occupied[start]) {
			if (!hasMergedCells) continue;
			if (span === 1) last.preferredPx = widthPx;
			else merged.push(gap);
			continue;
		}
		if (last.preferredFraction !== undefined || (span === 1 && fixed[end] === fixed[start]))
			continue;
		if (fixed[end - 1]! - fixed[start]! !== span - 1) continue;
		const remaining = widthPx - (widths[end - 1]! - widths[start]!);
		if (remaining > (last.preferredPx ?? 0)) last.preferredPx = remaining;
	}
	return merged;
}
