import type { LayoutBorder } from './input';

/**
 * The room a row reserves for a cell's top or bottom edge: a double rule's nominal width where the
 * row lays it out on one (`reservePx`), else the drawn width. Paint and shared-edge conflicts keep
 * reading `widthPx`.
 */
export function reservedBorderPx(border: LayoutBorder | undefined): number {
	return border ? (border.reservePx ?? border.widthPx) : 0;
}
