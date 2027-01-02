// The rows of tables with cell spacing once their page is known: `settleSpacedRows` gives the rows
// of a fragment their final places, boxes and frame, and `clipSpacedRows` cuts a nested table that
// a page break runs through (see `table-cell-spacing.ts`).
import { reservedBorderPx } from './border-reserve';
import type { LayoutBorder } from './input';
import type { LayoutCellGeometry, LayoutTableBox, LayoutTableRowBox } from './result';

const shiftUp = <T extends { yPx: number }>(boxes: readonly T[], by: number): T[] =>
	by ? boxes.map((box) => ({ ...box, yPx: box.yPx - by })) : [...boxes];

/** The rows below `index` that a merge starting in `geometry` covers in this fragment. */
function coveredRows(
	rows: readonly LayoutTableRowBox[],
	index: number,
	geometry: LayoutCellGeometry,
): LayoutCellGeometry[] {
	const covered: LayoutCellGeometry[] = [];
	if (!geometry.mergeOriginId) return covered;
	for (const row of rows.slice(index + 1)) {
		const next = row.geometry?.find(
			(cell) => cell.mergeContinuation && cell.mergeOriginId === geometry.mergeOriginId,
		);
		if (!next || row.repeated !== rows[index]!.repeated) break;
		covered.push(next);
	}
	return covered;
}

/**
 * Gives a merge a box for each run of rows that agree on its sides: every row has its own gap, and
 * nothing is drawn between two boxes (Word 16). A row without spacing draws its part as a plain cell.
 */
function boxMerge(
	parts: { cell: LayoutCellGeometry; row: LayoutTableRowBox; spaced: boolean }[],
	belowPx: number,
	bottom: LayoutBorder | undefined,
): void {
	const [first] = parts;
	const box = first?.cell.box;
	if (!first || !box) return;
	const runs = [[first]];
	for (const [offset, part] of parts.slice(1).entries()) {
		const above = parts[offset]!;
		if (!part.spaced) continue;
		part.cell.box = { topPx: 0, heightPx: 0 };
		const agrees =
			above.spaced &&
			Math.abs(part.cell.xPx - above.cell.xPx) < 0.01 &&
			Math.abs(part.cell.widthPx - above.cell.widthPx) < 0.01;
		if (agrees) runs.at(-1)!.push(part);
		else runs.push([part]);
	}
	if (runs.length > 1 || !parts.at(-1)!.spaced) box.mergedHeightPx = box.heightPx;
	for (const run of runs) {
		const { cell, row } = run[0]!;
		const end = run.at(-1)!;
		const closes = end === parts.at(-1);
		const bottomPx = end.row.yPx + end.row.heightPx - (closes ? belowPx : 0);
		cell.box!.heightPx = Math.max(0, bottomPx - row.yPx - cell.box!.topPx);
		if (!cell.borders) continue;
		const { top, bottom: _bottom, ...sides } = cell.borders;
		cell.borders = {
			...sides,
			...(top && cell === first.cell ? { top } : {}),
			...(bottom && closes ? { bottom } : {}),
		};
	}
}

/**
 * Places the boxes of a fragment's spaced rows once its rows are final: rows are moved to where
 * they are drawn (each was laid out with the table's borders of its own), every cell gets its box
 * and every row its part of the table's frame.
 */
export function settleSpacedRows(rows: LayoutTableRowBox[]): void {
	const spacings = rows.map((row) => row.spacing);
	rows.forEach((row, index) => {
		const spacing = spacings[index];
		if (!spacing) return;
		const joined = Boolean(spacings[index - 1]);
		const last = index === rows.length - 1;
		const up = joined ? spacing.outlineTopPx : 0;
		const gaveTop =
			!last && spacing.source.joinsNext ? reservedBorderPx(spacing.source.outline?.top) : 0;
		row.yPx += up;
		row.heightPx += gaveTop - up;
		if (up) {
			row.cells = row.cells.map((cell) => shiftUp(cell, up));
			if (row.cellTables) row.cellTables = row.cellTables.map((tables) => shiftUp(tables, up));
		}
		const height = up + (last ? 0 : spacing.outlineBottomPx);
		for (const geometry of row.geometry ?? []) {
			geometry.contentHeightPx -= height;
			if (geometry.alignmentHeightPx !== undefined) geometry.alignmentHeightPx -= height;
		}
		const { outline, shading, topEdge } = spacing.source;
		const top = index === 0 ? outline?.top : topEdge;
		row.frame = {
			xPx: spacing.leftPx,
			widthPx: spacing.rightPx - spacing.leftPx,
			borders: {
				...(top ? { top } : {}),
				...(outline?.left ? { left: outline.left } : {}),
				...(outline?.right ? { right: outline.right } : {}),
				...(last && outline?.bottom ? { bottom: outline.bottom } : {}),
			},
			...(shading ? { shading } : {}),
		};
	});
	const insetBelow = (index: number) => {
		const spacing = spacings[index];
		if (!spacing) return 0;
		const bottom = index === rows.length - 1 ? 0 : spacing.outlineBottomPx;
		return spacing.belowPx + spacing.borderBottomPx - bottom;
	};
	rows.forEach((row, index) => {
		const spacing = spacings[index];
		if (!spacing) return;
		for (const [column, geometry] of (row.geometry ?? []).entries()) {
			if (geometry.box) continue;
			const outlineTop = spacings[index - 1] ? 0 : spacing.outlineTopPx;
			// The sides of a merge that started on an earlier page go up to the table's border (Word 16).
			const reopens =
				geometry.mergeContinuation || (geometry.mergeEdges?.top && !geometry.borders?.top);
			const top = reopens
				? outlineTop
				: spacing.abovePx -
					spacing.outlineTopPx +
					outlineTop +
					spacing.borderTopPx +
					spacing.lowerPx[column]! -
					reservedBorderPx(geometry.borders?.top);
			const covered = coveredRows(rows, index, geometry);
			const lastIndex = index + covered.length;
			const lastRow = rows[lastIndex]!;
			const bottom = covered.at(-1)?.borders?.bottom ?? geometry.borders?.bottom;
			const below = Math.max(0, insetBelow(lastIndex) - reservedBorderPx(bottom));
			// The text of a merge stands in all of its rows, down to the last one's inset.
			if (covered.length) geometry.contentHeightPx += insetBelow(lastIndex) - insetBelow(index);
			const heightPx = Math.max(0, lastRow.yPx + lastRow.heightPx - row.yPx - below - top);
			geometry.box = { topPx: top, heightPx };
			if (covered.length)
				boxMerge(
					[geometry, ...covered].map((cell, offset) => ({
						cell,
						row: rows[index + offset]!,
						spaced: spacings[index + offset] !== undefined,
					})),
					below,
					bottom,
				);
		}
	});
	for (const row of rows) delete row.spacing;
}

/**
 * The rows of a nested spaced table between `top` and `bottom` (in the coordinates of the cell it
 * is in): where a page cuts it, a row closes its cells and the table's frame and opens them again.
 */
export function clipSpacedRows(
	table: LayoutTableBox,
	top: number,
	bottom: number,
	clipNested: (tables: LayoutTableBox[], start: number, end: number) => LayoutTableBox[],
): LayoutTableRowBox[] {
	const outlineTop = table.rows[0]?.frame?.borders.top;
	const outlineBottom = table.rows.at(-1)?.frame?.borders.bottom;
	// A cut leaves room for the table's border beyond the row it falls beside.
	const sliver = Math.max(reservedBorderPx(outlineTop), reservedBorderPx(outlineBottom)) + 1e-6;
	const kept = table.rows.filter((row) => {
		const rowTop = table.yPx + row.yPx;
		return Math.min(bottom, rowTop + row.heightPx) - Math.max(top, rowTop) > sliver;
	});
	return kept.map((row, index) => {
		const rowTop = table.yPx + row.yPx;
		const first = index === 0;
		const last = index === kept.length - 1;
		const from = first ? top : rowTop;
		const heightPx = (last ? bottom : rowTop + row.heightPx) - from;
		const { frame } = row;
		const edge = (side: 'top' | 'bottom', border: LayoutBorder | undefined, at: boolean) =>
			at && frame && !frame.borders[side] ? border : undefined;
		const openTop = edge('top', outlineTop, first);
		const closeBottom = edge('bottom', outlineBottom, last);
		return {
			...row,
			yPx: from - top,
			heightPx,
			...(frame && (openTop || closeBottom)
				? {
						frame: {
							...frame,
							borders: {
								...frame.borders,
								...(openTop ? { top: openTop } : {}),
								...(closeBottom ? { bottom: closeBottom } : {}),
							},
						},
					}
				: {}),
			...(row.geometry
				? {
						geometry: row.geometry.map((cell) => {
							if (!cell.box?.heightPx) return cell;
							const topPx = cell.box.topPx + reservedBorderPx(openTop);
							const below = Math.max(0, row.heightPx - cell.box.topPx - cell.box.heightPx);
							return {
								...cell,
								box: {
									topPx,
									heightPx: Math.max(0, heightPx - topPx - below - reservedBorderPx(closeBottom)),
								},
							};
						}),
					}
				: {}),
			...(row.cellTables
				? {
						cellTables: row.cellTables.map((nested) =>
							clipNested(nested, from - rowTop, from - rowTop + heightPx),
						),
					}
				: {}),
		};
	});
}
