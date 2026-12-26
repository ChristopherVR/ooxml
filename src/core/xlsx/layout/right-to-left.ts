// Right-to-left worksheets (Sheet Right-to-Left, `sheetView/@rightToLeft`): column A is at the
// right edge and the columns run to the left. Rows, columns and anchors are measured the same way
// in both directions, from the leading edge of column A; this is the one place that turns such a
// distance into a position on screen or on paper, and back. Text, pictures and drawings inside the
// boxes are not turned over.
import type { CellRange } from '../address';
import type { PixelBox } from './anchors';
import type { GridMetrics } from './metrics';
import type { NavigationKey } from './navigate';
import type { BordersView, CellView } from './types';

type Direction = Pick<GridMetrics, 'rightToLeft'>;

/**
 * The plane position of something `w` wide that starts `x` after the leading edge of column A. The
 * plane's origin is that edge, so a right-to-left sheet lies at its negative side. The function is
 * its own inverse, and does nothing for a left-to-right sheet.
 */
export const planeX = (metrics: Direction, x: number, w = 0): number =>
	metrics.rightToLeft ? 0 - x - w : x;

/** `planeX` for a box; also its own inverse. */
export const planeBox = <T extends PixelBox>(metrics: Direction, box: T): T =>
	metrics.rightToLeft ? { ...box, x: planeX(metrics, box.x, box.w) } : box;

/** A plane position kept from starting before column A. */
export const onPlane = (metrics: Direction, x: number, w: number): number =>
	planeX(metrics, Math.max(0, planeX(metrics, x, w)), w);

/** The plane rectangle of a range. */
export function rangePlaneBox(metrics: GridMetrics, { start, end }: CellRange): PixelBox {
	const x = metrics.colLeft(start.col);
	const y = metrics.rowTop(start.row);
	return planeBox(metrics, {
		x,
		y,
		w: metrics.colLeft(end.col + 1) - x,
		h: metrics.rowTop(end.row + 1) - y,
	});
}

/** Left and right swapped, as the side a text overflows to decides which columns it reaches. */
export function mirroredText<T extends Pick<CellView, 'hAlign'>>(view: T): T {
	if (view.hAlign !== 'left' && view.hAlign !== 'right') return view;
	return { ...view, hAlign: view.hAlign === 'left' ? 'right' : 'left' };
}

/** A cell's `left` border is on its leading edge (`start` in ISO 29500 Strict), here the right. */
export function mirroredBorders(borders: BordersView): BordersView {
	const { left, right, ...edges } = borders;
	if (!left && !right) return borders;
	return { ...edges, ...(right && { left: right }), ...(left && { right: left }) };
}

const SWAPPED: Partial<Record<NavigationKey, NavigationKey>> = {
	left: 'right',
	right: 'left',
	ctrlLeft: 'ctrlRight',
	ctrlRight: 'ctrlLeft',
};

/** The key that moves the way an arrow points on screen; the other keys follow the columns. */
export const screenKey = (metrics: Direction, key: NavigationKey): NavigationKey =>
	(metrics.rightToLeft && SWAPPED[key]) || key;
