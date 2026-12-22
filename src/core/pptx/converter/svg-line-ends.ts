import { svgAttributes as attrs } from './svg-xml';
import type { ShapeStyle } from '../core/types/shape-style';

type LineEnd = NonNullable<ShapeStyle['connectorEndArrow']>;
type EndSize = NonNullable<ShapeStyle['connectorEndArrowWidth']>;

/**
 * Line end sizes in line widths, as the editor draws them (`connector-markers` in `ooxml-ui/pptx`,
 * measured from PowerPoint's own export of triangle ends).
 */
const SIZE: ReadonlyMap<string, number> = new Map([
	['sm', 2],
	['med', 3],
	['lg', 5],
]);
const lineWidths = (size: EndSize | undefined) => SIZE.get(size ?? 'med') ?? 3;

/**
 * The `<marker>` for one line end, drawn in slide pixels: `auto-start-reverse` points a head at the
 * start of the line away from it, as the one at its end does.
 */
export function svgLineEndMarker(
	id: string,
	type: LineEnd,
	size: { width?: EndSize | undefined; length?: EndSize | undefined },
	line: { color: string; width: number; opacity?: number | undefined },
): string {
	const scale = Math.max(line.width, 0.01);
	const length = lineWidths(size.length) * scale;
	const width = lineWidths(size.width) * scale;
	const middle = width / 2;
	const paint = { fill: line.color, 'fill-opacity': line.opacity };
	let refX = length;
	let head: string;
	switch (type) {
		case 'oval':
			refX = length / 2;
			head = `<ellipse${attrs({ cx: refX, cy: middle, rx: refX, ry: middle, ...paint })} />`;
			break;
		case 'diamond':
			refX = length / 2;
			head = `<path${attrs({ d: `M${refX} 0 L${length} ${middle} L${refX} ${width} L0 ${middle} Z`, ...paint })} />`;
			break;
		case 'stealth':
			head = `<path${attrs({ d: `M0 0 L${length} ${middle} L0 ${width} L${length * 0.3} ${middle} Z`, ...paint })} />`;
			break;
		case 'arrow':
			refX = length * 0.9;
			head = `<path${attrs({
				d: `M${length * 0.1} ${width * 0.1} L${refX} ${middle} L${length * 0.1} ${width * 0.9}`,
				fill: 'none',
				stroke: line.color,
				'stroke-width': scale,
				'stroke-opacity': line.opacity,
			})} />`;
			break;
		default:
			head = `<path${attrs({ d: `M0 0 L${length} ${middle} L0 ${width} Z`, ...paint })} />`;
	}
	const frame = {
		id,
		viewBox: `0 0 ${length} ${width}`,
		markerWidth: length,
		markerHeight: width,
		refX,
		refY: middle,
		orient: 'auto-start-reverse',
		markerUnits: 'userSpaceOnUse',
		overflow: 'visible',
	};
	return `<marker${attrs(frame)}>${head}</marker>`;
}
