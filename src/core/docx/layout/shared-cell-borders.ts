import { reservedBorderPx } from './border-reserve';
import type { LayoutBorder, LayoutCellBorders, LayoutTableCell, LayoutTableRow } from './input';

/** ECMA-376 17.4.66 order of border styles for a tie in weight: the earlier one wins. */
const STYLE_RANK: Record<LayoutBorder['style'], number> = {
	solid: 1,
	double: 3,
	dotted: 4,
	dashed: 5,
};

/** The tie-break keys of a border colour: the darker one wins (R+B+2G, then B+2G, then G). */
function colourKeys(color: string): number[] {
	const hex = /^#?([0-9a-f]{6})$/i.exec(color)?.[1];
	if (!hex) return [0, 0, 0];
	const [r, g, b] = [0, 2, 4].map((at) => Number.parseInt(hex.slice(at, at + 2), 16)) as [
		number,
		number,
		number,
	];
	return [r + b + 2 * g, b + 2 * g, g];
}

/**
 * Picks the border Word draws on an edge two cells share (#597): nil/absent never erases a visible
 * one; the heavier wins; at equal weight the style earlier in the list (single before dashed),
 * then the darker colour (measured, `tables-layout` s07). A full tie keeps the first cell's.
 */
export function strongerBorder(
	first: LayoutBorder | undefined,
	second: LayoutBorder | undefined,
): LayoutBorder | undefined {
	if (!first) return second;
	if (!second) return first;
	if (Math.abs(first.widthPx - second.widthPx) > 1e-6)
		return first.widthPx > second.widthPx ? first : second;
	const rank = STYLE_RANK[first.style] - STYLE_RANK[second.style];
	if (rank) return rank < 0 ? first : second;
	const a = colourKeys(first.color);
	const b = colourKeys(second.color);
	for (let index = 0; index < a.length; index++)
		if (a[index] !== b[index]) return a[index]! < b[index]! ? first : second;
	return first;
}

/** Resolves conflicting shared borders between adjacent cells so the stronger side wins on both cells (#597). */
export function resolveSharedCellBorders(
	rows: LayoutTableRow[],
	gridIndexes: number[][],
	/** The cell spacing of the rows that have some: their cells share no border. */
	spacing?: readonly (number | undefined)[],
): void {
	const setSide = (
		cell: LayoutTableCell,
		side: keyof LayoutCellBorders,
		value: LayoutBorder | undefined,
	) => {
		if (!value) return;
		if (!cell.borders) cell.borders = {};
		cell.borders[side] = value;
	};
	for (let r = 0; r < rows.length; r++) {
		const row = rows[r]!;
		// Cells with space between them share no border.
		const last = spacing?.[r] === undefined ? row.cells.length - 1 : 0;
		for (let c = 0; c < last; c++) {
			const leftCell = row.cells[c]!;
			const rightCell = row.cells[c + 1]!;
			const winner = strongerBorder(leftCell.borders?.right, rightCell.borders?.left);
			setSide(leftCell, 'right', winner);
			setSide(rightCell, 'left', winner);
		}
		if (r + 1 >= rows.length) continue;
		if (spacing && (spacing[r] ?? spacing[r + 1]) !== undefined) continue;
		const nextRow = rows[r + 1]!;
		const upperStarts = gridIndexes[r]!;
		const lowerStarts = gridIndexes[r + 1]!;
		// Both rows are in grid order, so the lower cells that overlap an upper cell form a window
		// that only moves right: the pass costs the cells of the two rows, not their product.
		let first = 0;
		for (let c = 0; c < row.cells.length; c++) {
			const upper = row.cells[c]!;
			const uStart = upperStarts[c]!;
			const uEnd = uStart + (upper.gridSpan ?? 1);
			while (
				first < nextRow.cells.length &&
				lowerStarts[first]! + (nextRow.cells[first]!.gridSpan ?? 1) <= uStart
			)
				first++;
			for (let nc = first; nc < nextRow.cells.length; nc++) {
				const lower = nextRow.cells[nc]!;
				const lStart = lowerStarts[nc]!;
				if (lStart >= uEnd) break;
				if (lower.verticalMerge === 'continue') {
					// The edge a merge hides still takes its stronger side's room in the row (Word 16).
					const hidden = strongerBorder(upper.mergeEdges?.bottom, lower.mergeEdges?.top);
					if (hidden) lower.mergeRoomTop = hidden;
					continue;
				}
				const lEnd = lStart + (lower.gridSpan ?? 1);
				if (lEnd <= uStart) continue;
				const winner = strongerBorder(upper.borders?.bottom, lower.borders?.top);
				if (winner !== upper.borders?.bottom)
					upper.ownBottomPx ??= reservedBorderPx(upper.borders?.bottom);
				setSide(upper, 'bottom', winner);
				setSide(lower, 'top', winner);
			}
		}
	}
}
