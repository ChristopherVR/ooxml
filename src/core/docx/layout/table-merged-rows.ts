import type { LayoutTableRow } from './input';
import type { RowLayout } from './table-layout';
import { rowStartHeight } from './table-keep-next';
import type { LayoutTableRowBox } from './result';

/**
 * Heights of rows that a vertical merge spans. Word sizes every row from its own cells, then lets
 * the text of a merged cell that is taller than the rows it covers grow the LAST spanned row
 * (measured in `word-table.test.ts`). A merge that would not fit the space left in the column
 * keeps the older behaviour: its text counts in the first row, which the row splitter can cut.
 */
export class MergedRowPlan {
	private readonly legacy = new Set<LayoutTableRow>();
	private readonly minimum = new Map<LayoutTableRow, number>();
	private readonly cache = new Map<LayoutTableRow, LayoutTableRow>();

	constructor(private readonly rows: readonly LayoutTableRow[]) {}

	private apply(source: LayoutTableRow): LayoutTableRow {
		const minimum = this.minimum.get(source);
		if (minimum === undefined && !this.legacy.has(source)) return source;
		return {
			...source,
			...(minimum === undefined ? {} : { mergedMinimumHeightPx: minimum }),
			...(this.legacy.has(source) ? { mergedTextInRow: true } : {}),
		};
	}

	/** The row to lay out and place (the source row itself when the plan leaves it alone). */
	effective(source: LayoutTableRow): LayoutTableRow {
		let row = this.cache.get(source);
		if (!row) {
			row = this.apply(source);
			this.cache.set(source, row);
		}
		return row;
	}

	/** Plans the rows a merge starting at `index` covers, given the room left for them. */
	plan(
		index: number,
		layout: (row: LayoutTableRow, source: LayoutTableRow) => RowLayout,
		availablePx: number,
		freshAvailablePx?: () => number,
	): void {
		const start = this.rows[index];
		const spans = start?.cells.map((cell) => cell.rowSpan ?? 1) ?? [];
		const longest = Math.max(1, ...spans);
		if (!start || longest < 2) return;
		const covered = this.rows.slice(index, index + longest);
		const natural = covered.map((row) => layout(this.apply(row), row));
		const heights = natural.map((item) => item.heightPx);
		let grows = false;
		spans.forEach((span, cell) => {
			if (span < 2) return;
			const count = Math.min(span, covered.length);
			// The merged cell has no bottom edge of its own: the last spanned row's border closes it.
			const need =
				(natural[0]?.geometry[cell]?.contentHeightPx ?? 0) +
				(natural[count - 1]?.borderBottomPx ?? 0);
			const have = heights.slice(0, count).reduce((sum, h) => sum + h, 0);
			if (need > have) {
				heights[count - 1] = (heights[count - 1] ?? 0) + need - have;
				grows = true;
			}
		});
		// A merge whose text already fits the rows it covers changes no row, so a last row that
		// breaks across pages leaves the first row at its natural height, as in Word.
		const spanHeight = heights.reduce((sum, h) => sum + h, 0);
		if (grows && spanHeight > availablePx) {
			// If the first row moves intact, measure the merge against its new column.
			const first = natural[0]!;
			if (
				rowStartHeight(start, first) <= availablePx ||
				spanHeight > (freshAvailablePx?.() ?? availablePx)
			) {
				this.legacy.add(start);
				return;
			}
		}
		covered.forEach((row, at) => {
			const grown = heights[at]! - natural[at]!.heightPx;
			if (grown > 1e-6 && row.heightRule !== 'exact')
				this.minimum.set(row, heights[at]! - (natural[at]!.borderBottomPx ?? 0));
		});
	}
}

/** Extend a merged cell's shading and alignment over its rows within this fragment. */
export function alignMergedCells(rows: LayoutTableRowBox[]): void {
	rows.forEach((row, index) => {
		for (const geometry of row.geometry ?? []) {
			const count = geometry.mergeRows ?? 1;
			if (count < 2) continue;
			const covered = rows.slice(index, index + count);
			if (covered.length < count || covered.some((item) => item.repeated !== row.repeated))
				continue;
			shadeMergedContinuations(geometry, covered);
			if (!geometry.verticalAlign || geometry.verticalAlign === 'top') continue;
			const last = covered[count - 1]!;
			geometry.alignmentHeightPx = last.yPx + last.heightPx - row.yPx;
		}
	});
}

function shadeMergedContinuations(
	start: NonNullable<LayoutTableRowBox['geometry']>[number],
	covered: LayoutTableRowBox[],
): void {
	if (!start.shading) return;
	for (const row of covered.slice(1)) {
		const part = row.geometry?.find(
			(item) =>
				Math.abs(item.xPx - start.xPx) < 0.5 && Math.abs(item.widthPx - start.widthPx) < 0.5,
		);
		if (part && !part.shading) part.shading = start.shading;
	}
}
