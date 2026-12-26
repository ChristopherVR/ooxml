import type { LayoutBorder, LayoutTableCell } from './input';

/**
 * The room a row reserves for a cell's top or bottom edge: a double rule's nominal width where the
 * row lays it out on one (`reservePx`), else the drawn width. Paint and shared-edge conflicts keep
 * reading `widthPx`.
 */
export function reservedBorderPx(border: LayoutBorder | undefined): number {
	return border ? (border.reservePx ?? border.widthPx) : 0;
}

/** The width of a cell's left or right edge; at the edges of a table with cell spacing, the table's. */
export function sideEdgePx(cell: LayoutTableCell | undefined, side: 'left' | 'right'): number {
	return cell?.edgePx?.[side] ?? cell?.borders?.[side]?.widthPx ?? 0;
}
