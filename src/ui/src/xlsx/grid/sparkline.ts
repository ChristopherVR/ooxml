// Paints the core's sparkline shapes as an SVG filling the host cell, behind the cell's text and
// borders.
import { sparklineShapes, type SparklineView } from 'ooxml-core/xlsx';
import { svgNode } from './dom';

/** Builds the `<svg class="xg-spark">` for a `w` x `h` px cell at `zoom` percent. */
export function sparklineSvg(
	doc: Document,
	view: SparklineView,
	w: number,
	h: number,
	zoom: number,
): Element {
	const size = (n: number) => Math.round(n * 100) / 100;
	return svgNode(
		doc,
		`<svg class="xg-spark" width="${size(w)}" height="${size(h)}" aria-hidden="true">${sparklineShapes(view, w, h, zoom / 100)}</svg>`,
	);
}
