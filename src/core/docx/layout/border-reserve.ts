import type { LayoutBorder, LayoutTableCell } from './input';

/**
 * The room a row reserves for a cell's top or bottom edge: a double rule's nominal width where the
 * row lays it out on one (`reservePx`), else the drawn width. Paint and shared-edge conflicts keep
 * reading `widthPx`.
 */
export function reservedBorderPx(border: LayoutBorder | undefined): number {
	return border ? (border.reservePx ?? border.widthPx) : 0;
}

/**
 * How much of a row's bottom border is the top border of the row below. That part may run past the
 * bottom of the page, where Word draws it above the row below; the row's own bottom border may not
 * (Word 16, `__fixtures__/table-page-end`).
 */
export function borrowedBottomPx(
	cells: readonly Pick<LayoutTableCell, 'borders' | 'ownBottomPx'>[],
	borderBottomPx: number,
): number {
	const own = cells.map((cell) => cell.ownBottomPx ?? reservedBorderPx(cell.borders?.bottom));
	return Math.max(0, borderBottomPx - Math.max(0, ...own));
}

/** The width of a cell's left or right edge; at the edges of a table with cell spacing, the table's. */
export function sideEdgePx(cell: LayoutTableCell | undefined, side: 'left' | 'right'): number {
	return cell?.edgePx?.[side] ?? cell?.borders?.[side]?.widthPx ?? 0;
}
