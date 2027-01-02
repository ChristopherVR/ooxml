// The columns of an AutoFit table before their widths are shared out: the grid without the
// boundaries that no cell uses, and per column what its cells, gaps and merged cells ask for.
import type { LayoutBlock, LayoutTable, LayoutTableCell } from './input';
import type { TextMeasurer } from './measure';
import { DIRECT_SPAN_SUM } from './grid-sums';
import { cellRange, sideStrokesPx, TWIP_PX, type ContentRange } from './table-autofit-measure';
import type { AutofitColumn } from './table-autofit-distribute';
import { applyRowGaps, rowGaps } from './table-autofit-gaps';
import { applyPreferredSpans, needPx, type PreferredSpan } from './table-autofit-spans';

export interface PlacedCell {
	cell: LayoutTableCell;
	start: number;
	span: number;
}

export interface AutofitGrid {
	columns: AutofitColumn[];
	/** The cells of each row on these columns. */
	rows: PlacedCell[][];
}

/** The cells of each row on the columns of `w:tblGrid`. */
export function placedCells(table: LayoutTable): PlacedCell[][] {
	return table.rows.map((row) => {
		let start = row.gridBefore ?? 0;
		return row.cells.map((cell) => {
			const span = Math.max(1, cell.gridSpan ?? 1);
			const placed = { cell, start, span };
			start += span;
			return placed;
		});
	});
}

/**
 * Word drops a boundary of the grid that no cell starts or ends at. Returns the column that each
 * grid column falls in, or undefined when all boundaries are used.
 */
function mergedGridColumns(rows: PlacedCell[][], count: number): number[] | undefined {
	const used = new Array<boolean>(count + 1).fill(false);
	for (const row of rows)
		for (const { start, span } of row) {
			if (start <= count) used[start] = true;
			if (start + span <= count) used[start + span] = true;
		}
	if (!used.includes(false, 1) || used.indexOf(false, 1) >= count) return undefined;
	let column = -1;
	const map = used.map((starts, index) => (starts || !index ? ++column : column));
	// The end of the grid, whether or not a row reaches it.
	if (!used[count]) map[count] = column + 1;
	return map;
}

/** Spreads `total` over the columns in proportion to `weight`, raising only where it adds room. */
function spread(
	columns: AutofitColumn[],
	total: number,
	weight: (column: AutofitColumn) => number,
	apply: (column: AutofitColumn, share: number) => void,
): void {
	const sum = columns.reduce((acc, column) => acc + weight(column), 0);
	for (const column of columns)
		apply(column, sum > 0 ? (total * weight(column)) / sum : total / columns.length);
}

/** The cell with the preferred width of its columns alone: a merged box runs over their gaps. */
function withoutInnerGaps(placed: PlacedCell, spacingPx: number): PlacedCell {
	const { cell, span } = placed;
	if (span < 2 || cell.preferredWidthPx === undefined) return placed;
	const preferredWidthPx = Math.max(0, cell.preferredWidthPx - 2 * spacingPx * (span - 1));
	return { ...placed, cell: { ...cell, preferredWidthPx } };
}

/** Column minimum, maximum and preferred widths from the cells. */
export function measureColumns(
	table: LayoutTable,
	gridCount: number,
	measurer: TextMeasurer,
	nestedRange: (table: Extract<LayoutBlock, { kind: 'table' }>) => ContentRange,
): AutofitGrid {
	const { cellSpacing } = table;
	const gridRows = placedCells(table);
	const ranges = new Map<LayoutTableCell, ContentRange>();
	const rangeOf = (cell: LayoutTableCell) => {
		let range = ranges.get(cell);
		if (!range) {
			range = cellRange(cell, measurer, nestedRange, cellSpacing !== undefined);
			ranges.set(cell, range);
		}
		return range;
	};
	const map = mergedGridColumns(gridRows, gridCount);
	const grid = columnsOn(table, gridRows, map, map ? map[gridCount]! : gridCount, rangeOf);
	const unsized = grid.unsized.includes(true) && withoutColumns(grid.unsized, map, gridCount);
	return unsized ? columnsOn(table, gridRows, unsized.map, unsized.count, rangeOf) : grid;
}

/** The grid boundaries of `map` without the columns that `left` marks. */
function withoutColumns(
	left: readonly boolean[],
	map: readonly number[] | undefined,
	gridCount: number,
): { map: number[]; count: number } {
	let count = 0;
	const at = [...left.map((out) => (out ? count : count++)), count];
	return {
		map: Array.from({ length: gridCount + 1 }, (_, index) => at[map ? map[index]! : index]!),
		count,
	};
}

/** The cells on the `count` columns that `map` leaves of the grid, and what those ask for. */
function columnsOn(
	table: LayoutTable,
	gridRows: PlacedCell[][],
	map: readonly number[] | undefined,
	count: number,
	rangeOf: (cell: LayoutTableCell) => ContentRange,
): AutofitGrid & { unsized: boolean[] } {
	let rows = gridRows;
	const rowEnds = rows.map((row) => {
		const cell = row.at(-1);
		return cell ? cell.start + cell.span : 0;
	});
	const columnAt = (gridColumn: number) => (map ? (map[gridColumn] ?? count) : gridColumn);
	if (map) {
		rows = rows.map((row) =>
			row.map(({ cell, start, span }) => {
				const at = columnAt(start);
				return { cell, start: at, span: Math.max(1, columnAt(start + span) - at) };
			}),
		);
	}
	const columns: AutofitColumn[] = Array.from({ length: count }, () => ({ minPx: 0, maxPx: 0 }));
	// Columns that some unmerged cell starts in, and those that a merged cell covers.
	const ownCell = new Array<boolean>(count).fill(false);
	const covered = new Array<boolean>(count).fill(false);
	const spans: { placed: PlacedCell; range: ContentRange }[] = [];
	const { cellSpacing } = table;
	for (const [index, row] of rows.entries()) {
		if (table.rows[index]?.fixedGrid) continue;
		for (const cell of row) {
			if (cell.start >= count) continue;
			const placed = cellSpacing?.gridPx ? withoutInnerGaps(cell, cellSpacing.gridPx) : cell;
			const range = { ...rangeOf(placed.cell) };
			if (placed.span > 1) {
				if (cellSpacing?.gridPx) {
					const gaps = 2 * cellSpacing.gridPx * (placed.span - 1);
					range.minPx = Math.max(0, range.minPx - gaps);
					range.maxPx = Math.max(0, range.maxPx - gaps);
				}
				covered.fill(true, placed.start, placed.start + placed.span);
				spans.push({ placed, range });
				continue;
			}
			ownCell[placed.start] = true;
			const column = columns[placed.start]!;
			const margins =
				(placed.cell.padding?.left ?? 0) +
				(placed.cell.padding?.right ?? 0) +
				(cellSpacing ? sideStrokesPx(placed.cell) : 0);
			column.marginPx = Math.max(column.marginPx ?? 0, margins);
			column.minPx = Math.max(column.minPx, range.minPx);
			column.maxPx = Math.max(column.maxPx, range.maxPx);
			const { preferredWidthPx, preferredFraction } = placed.cell;
			if (preferredWidthPx !== undefined)
				column.preferredPx = Math.max(column.preferredPx ?? 0, preferredWidthPx);
			else {
				if (preferredFraction)
					column.preferredFraction = Math.max(column.preferredFraction ?? 0, preferredFraction);
				// Below a cell with a preferred width in twips, one without counts with its whole text
				// (Word 16).
				if (column.preferredPx !== undefined)
					column.preferredPx = Math.max(column.preferredPx, range.maxPx);
			}
		}
	}
	const gaps = rowGaps(table.rows, rowEnds, count, columnAt);
	// Word drops a column that no row has a cell in: a gap shared by every row, or the rest of a
	// grid with more columns than the rows. A zero preference keeps it out of the extra space in a
	// wider table.
	const dropped = ownCell.map((own, index) => !own && !covered[index]);
	for (const [index, drop] of dropped.entries()) if (drop) columns.at(index)!.preferredPx = 0;
	const preferred: PreferredSpan[] = applyRowGaps(
		gaps.filter(({ start, span }) => !dropped.slice(start, start + span).every(Boolean)),
		columns,
		ownCell,
	);
	for (const { placed } of spans) {
		const { preferredWidthPx: widthPx, preferredFraction: fraction } = placed.cell;
		if (widthPx === undefined && !fraction) continue;
		preferred.push({ start: placed.start, end: placed.start + placed.span, widthPx, fraction });
	}
	if (preferred.length) applyPreferredSpans(columns, preferred);
	// A column that only merged cells cover takes no room when they give it no width (Word 16).
	const unsized = columns.map(
		(column, index) =>
			covered[index]! && !ownCell[index] && !column.preferredFraction && needPx(column) === 0,
	);
	applySpanContent(columns, spans, ownCell);
	return { columns, rows, unsized };
}

/** Room for the content of merged cells: their longest words, and their text without wrapping. */
function applySpanContent(
	columns: AutofitColumn[],
	spans: { placed: PlacedCell; range: ContentRange }[],
	ownCell: readonly boolean[],
): void {
	spans.sort((a, b) => a.placed.span - b.placed.span);
	// A span that repeats one already applied (same columns, same measured range and preferred
	// width) cannot raise anything again, so tables that repeat a wide merged cell on every row
	// pay for it once instead of once per row.
	const applied = new Set<string>();
	for (const { placed, range } of spans) {
		const preferred = placed.cell.preferredWidthPx;
		// Only wide spans are deduplicated: re-spreading a short one can still move columns by a
		// pixel, and ordinary tables keep the widths they always had.
		if (placed.span > DIRECT_SPAN_SUM) {
			const key = `${placed.start}:${placed.span}:${range.minPx}:${range.maxPx}:${preferred}`;
			if (applied.has(key)) continue;
			applied.add(key);
		}
		const covered = columns.slice(placed.start, placed.start + placed.span);
		if (range.minPx > covered.reduce((sum, column) => sum + column.minPx, 0)) {
			const fitted = covered.every(
				(column) => column.preferredPx !== undefined && column.minPx <= column.preferredPx,
			);
			const preferredTotal = fitted
				? covered.reduce((sum, column) => sum + column.preferredPx!, 0)
				: 0;
			// With a consistent authored grid, a column that only exists under merged cells has no
			// unmerged content to weight it. Keep its inferred share instead of assigning its room
			// to the other columns. Preserve the existing rule for no-wrap spans independently.
			const preservePreferred =
				fitted &&
				preferred !== undefined &&
				Math.abs(preferred - preferredTotal) < TWIP_PX / 2 &&
				((placed.cell.noWrap && preferred === range.minPx) ||
					(preferredTotal >= range.minPx - TWIP_PX / 2 &&
						ownCell.slice(placed.start, placed.start + placed.span).includes(false)));
			spread(
				covered,
				range.minPx,
				(column) => (preservePreferred ? column.preferredPx! : column.minPx + column.maxPx),
				(column, share) => {
					column.minPx = Math.max(column.minPx, share);
					column.maxPx = Math.max(column.maxPx, column.minPx);
				},
			);
		}
		// The text of a merged cell with a width of its own may wrap in it, however long it is.
		if (preferred !== undefined) continue;
		// Any other merged text widens its columns, those with a preferred width too (Word 16).
		if (range.maxPx > covered.reduce((sum, column) => sum + needPx(column), 0))
			spread(covered, range.maxPx, needPx, (column, share) => {
				column.maxPx = Math.max(column.maxPx, share);
				if (column.preferredPx !== undefined)
					column.preferredPx = Math.max(column.preferredPx, share);
			});
	}
}
