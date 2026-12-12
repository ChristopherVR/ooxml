import type { XmlElement } from '../xml/index';
import {
	buildChartGradientDef,
	svgGradientStops,
	type ChartGradientBounds,
	type ChartGradientFill,
	type ChartSvgGradientStop,
} from './gradient-definition';
import { rectPathGradientSides, resolveInnerRect } from './rect-path-gradient';
import { appendSvg } from './svg-elements';

function appendStops(node: XmlElement, stops: ChartSvgGradientStop[]): void {
	for (const stop of stops)
		appendSvg(node, 'stop', {
			offset: stop.offset,
			'stop-color': stop.color,
			'stop-opacity': stop.opacity ?? 1,
		});
}

/** Draw all paths in the same local coordinate space, even for a multi-part shape.
 * Keep the rectangular field as vector polygons so PDF can use the same artwork. */
export function shapeGradient(
	defs: XmlElement,
	id: string,
	fill: ChartGradientFill,
	bounds: ChartGradientBounds,
	outline = false,
): { paint: string; clip?(parent: XmlElement, d: string, evenOdd: boolean): void } | undefined {
	const { width, height } = bounds;
	if (!fill.stops.length || width <= 0 || height <= 0) return;
	const rectangular = fill.path === 'rect' || (fill.path === 'shape' && bounds.shape === 'rect');
	if (!rectangular || outline) {
		const def = buildChartGradientDef(id, rectangular ? { ...fill, path: 'circle' } : fill, bounds);
		if (def.kind === 'rectPath') return;
		const transform = def.kind === 'radialGradient' ? def.gradientTransform : undefined;
		const gradient = appendSvg(defs, def.kind, {
			id,
			gradientUnits: 'userSpaceOnUse',
			gradientTransform: `scale(${width} ${height})${transform ? ` ${transform}` : ''}`,
			...(def.kind === 'linearGradient'
				? { x1: def.x1, y1: def.y1, x2: def.x2, y2: def.y2 }
				: { cx: def.cx, cy: def.cy, r: def.r }),
		});
		appendStops(gradient, def.stops);
		return { paint: `url(#${id})` };
	}
	const stops = svgGradientStops(fill);
	const inner = resolveInnerRect(fill.fillToRect, fill.focalPoint);
	const sides = rectPathGradientSides(inner);
	for (const side of sides) {
		const [x1, y1, x2, y2] = side.v;
		const gradient = appendSvg(defs, 'linearGradient', {
			id: `${id}-${side.id}`,
			gradientUnits: 'userSpaceOnUse',
			x1: x1!,
			y1: y1!,
			x2: x2!,
			y2: y2!,
		});
		appendStops(gradient, stops);
	}
	let index = 0;
	return {
		paint: 'none',
		clip(parent: XmlElement, d: string, evenOdd: boolean) {
			const clip = `${id}-clip-${index++}`;
			appendSvg(appendSvg(defs, 'clipPath', { id: clip }), 'path', {
				d,
				'clip-rule': evenOdd ? 'evenodd' : 'nonzero',
			});
			const layer = appendSvg(parent, 'g', { 'clip-path': `url(#${clip})` });
			const field = appendSvg(layer, 'g', {
				transform: `scale(${width / 100} ${height / 100})`,
				'shape-rendering': 'crispEdges',
			});
			for (const side of sides)
				appendSvg(field, 'polygon', {
					points: side.pts.join(' '),
					fill: `url(#${id}-${side.id})`,
				});
			const { left, top, right, bottom } = inner;
			if (right > left && bottom > top)
				appendSvg(field, 'rect', {
					x: left,
					y: top,
					width: right - left,
					height: bottom - top,
					fill: stops[0]!.color,
					'fill-opacity': stops[0]!.opacity ?? 1,
				});
		},
	};
}
