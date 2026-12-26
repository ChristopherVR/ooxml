import type { LayoutTableRow } from './input';
import type { AutofitColumn } from './table-autofit-distribute';
import type { PreferredSpan } from './table-autofit-spans';

/** The place of a gap among the columns. */
export interface GapColumns {
	start: number;
	span: number;
	widthPx?: number | undefined;
	fraction?: number | undefined;
}

const isWidth = (value: number | undefined): value is number =>
	value !== undefined && value > 0 && Number.isFinite(value);

/**
 * The gaps that rows leave before and after their cells, the last one of each place: Word takes
 * its width, not the widest (`table-autofit-gaps.test.ts`). `columnAt` maps a grid column.
 */
export function rowGaps(
	rows: readonly LayoutTableRow[],
	rowEnds: readonly number[],
	count: number,
	columnAt: (gridColumn: number) => number,
): GapColumns[] {
	const gaps = new Map<string, GapColumns>();
	for (const [index, row] of rows.entries()) {
		if (row.fixedGrid || (!row.gridBefore && !row.gridAfter)) continue;
		for (const [from, columns, widthPx, fraction] of [
			[0, row.gridBefore ?? 0, row.widthBeforePx, row.widthBeforeFraction],
			[rowEnds[index]!, row.gridAfter ?? 0, row.widthAfterPx, row.widthAfterFraction],
		] as const) {
			const start = columnAt(from);
			const span = columnAt(from + columns) - start;
			// One width that is no number would turn every column into one.
			if (!(span > 0) || start + span > count) continue;
			if (isWidth(widthPx)) gaps.set(`${start}:${span}`, { start, span, widthPx });
			else if (isWidth(fraction)) gaps.set(`${start}:${span}`, { start, span, fraction });
		}
	}
	return [...gaps.values()];
}

/**
 * What the gaps ask of the columns in Word 16 (`table-autofit-gaps.test.ts`). A gap never gives an
 * automatic column a width: only where a cell prefers one does the gap compete with it, by its
 * width or by its share of the table. A gap over several columns that prefer widths adds what
 * they lack to the last one; as a share it says nothing. Returns the gaps to treat as merged cells,
 * over columns that only merged cells cover.
 */
export function applyRowGaps(
	gaps: readonly GapColumns[],
	columns: AutofitColumn[],
	/** Columns with a cell of their own. */
	ownCell: readonly boolean[],
): PreferredSpan[] {
	if (!gaps.length) return [];
	// Every gap is measured against the cells, even where gaps overlap.
	const cells = columns.map((column) => ({ ...column }));
	const merged: PreferredSpan[] = [];
	for (const { start, span, widthPx, fraction } of gaps) {
		const end = start + span;
		const last = columns[end - 1]!;
		const own = cells[end - 1]!;
		if (!ownCell.slice(start, end).includes(true)) {
			if (span === 1) {
				if (fraction !== undefined) last.preferredFraction = fraction;
				else last.preferredPx = widthPx!;
			} else if (widthPx !== undefined) merged.push({ start, end, widthPx });
			continue;
		}
		if (span === 1) {
			if (own.preferredPx === undefined && own.preferredFraction === undefined) continue;
			if (fraction !== undefined)
				last.preferredFraction = Math.max(own.preferredFraction ?? 0, fraction);
			else last.preferredPx = Math.max(own.preferredPx ?? own.maxPx, widthPx!);
			continue;
		}
		if (widthPx === undefined || own.preferredFraction !== undefined) continue;
		const before = cells.slice(start, end - 1);
		if (!before.every((column) => column.preferredPx !== undefined && !column.preferredFraction))
			continue;
		const left = widthPx - before.reduce((sum, column) => sum + column.preferredPx!, 0);
		if (left > (last.preferredPx ?? 0)) last.preferredPx = left;
	}
	return merged;
}
