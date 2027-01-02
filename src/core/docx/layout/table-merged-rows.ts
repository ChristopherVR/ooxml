import type { LayoutTableRow } from './input';
import type { RowLayout } from './table-layout';
import type { LayoutCellGeometry, LayoutTableRowBox } from './result';
import { spacedClosingPx } from './table-cell-spacing';

type MergeRow = Pick<RowLayout, 'spacing' | 'borderBottomPx' | 'marginBottomPx'>;

/** What a row keeps clear below the text of a merge that ends in it. */
export function mergeClosingPx(row: MergeRow): number {
	// The merged cell has no bottom edge of its own: the last spanned row's border closes it, below
	// the bottom margin of that row (Word 16, `__fixtures__/table-page-end`).
	return row.spacing
		? spacedClosingPx(row.spacing)
		: (row.borderBottomPx ?? 0) + (row.marginBottomPx ?? 0);
}

/** How far the text of a merge reaches below the top of its first row, without what closes it. */
export function mergeTextPx(first: LayoutCellGeometry, row: MergeRow): number {
	return (
		first.contentHeightPx -
		(row.spacing ? spacedClosingPx(row.spacing) : (first.mergeEnd?.marginPx ?? 0))
	);
}

/** A merge by the indexes of its first and last row, and of its cell in the first one. */
interface RowMerge {
	first: number;
	last: number;
	cell: number;
}

/**
 * Heights of rows that a vertical merge spans. Word sizes every row from its own cells, then lets
 * the text of a merged cell that is taller than the rows it covers grow the LAST spanned row
 * (measured in `word-table.test.ts`), the merges that end first before those that go on past them.
 * Across a page break the text continues in the merge's next row there and the grown row splits
 * (`table-merge-carry.ts`).
 */
export class MergedRowPlan {
	private readonly minimum = new Map<LayoutTableRow, number>();
	private readonly cache = new Map<LayoutTableRow, LayoutTableRow>();
	/** The planned rows: those that merges which share rows cover together. */
	private start = 0;
	private end = 0;
	private widthPx: number | undefined;

	constructor(private readonly rows: readonly LayoutTableRow[]) {}

	/** The row to lay out and place (the source row itself when the plan leaves it alone). */
	effective(source: LayoutTableRow): LayoutTableRow {
		let row = this.cache.get(source);
		if (!row) {
			const minimum = this.minimum.get(source);
			row = minimum === undefined ? source : { ...source, mergedMinimumHeightPx: minimum };
			this.cache.set(source, row);
		}
		return row;
	}

	/** Plans the rows that the merges at `index` cover, once for each width of the column. */
	plan(index: number, widthPx: number, layout: (row: LayoutTableRow) => RowLayout): void {
		const inside = index < this.end;
		if (inside && widthPx === this.widthPx) return;
		this.widthPx = widthPx;
		if (!inside) this.start = index;
		const merges = this.mergesFrom(this.start);
		if (!merges.length) return;
		const covered = this.rows.slice(this.start, this.end);
		const natural = covered.map(layout);
		const heights = natural.map((item) => item.heightPx);
		for (const { first, last, cell } of merges) {
			if (covered[last]!.heightRule === 'exact') continue;
			const geometry = natural[first]!.geometry[cell];
			if (!geometry) continue;
			let missing = mergeTextPx(geometry, natural[first]!) + mergeClosingPx(natural[last]!);
			// Rows overlap by the borders between them, which each was laid out with.
			for (let at = first; at <= last; at++)
				missing -= heights[at]! - (at < last ? (natural[at]!.borderBottomPx ?? 0) : 0);
			if (missing > 0) heights[last]! += missing;
		}
		for (const [at, row] of covered.entries()) {
			this.minimum.delete(row);
			this.cache.delete(row);
			const { heightPx, spacing, borderBottomPx } = natural[at]!;
			if (heights[at]! - heightPx > 1e-6)
				this.minimum.set(row, heights[at]! - (spacing ? 0 : (borderBottomPx ?? 0)));
		}
	}

	/** The merges from row `start` on that share rows, in the order in which they end. */
	private mergesFrom(start: number): RowMerge[] {
		const merges: RowMerge[] = [];
		this.end = start + 1;
		for (let at = start; at < this.end; at++)
			for (const [cell, { rowSpan = 1 }] of this.rows[at]?.cells.entries() ?? []) {
				if (rowSpan < 2) continue;
				const end = Math.min(at + rowSpan, this.rows.length);
				merges.push({ first: at - start, last: end - 1 - start, cell });
				this.end = Math.max(this.end, end);
			}
		return merges.sort((a, b) => a.last - b.last || a.first - b.first);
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
