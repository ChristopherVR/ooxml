import type {
	VisioStyle,
	VisioMatrix,
	VisioLinearGradient,
	VisioRadialGradient,
	VisioGradientPaint,
} from 'ooxml-core/visio';
import {
	composeVisioTransform,
	visioArrowReach,
	visioFillPatternTransform,
	visioRenderedGradientStops,
	visioSampledStopsKey,
	visioStrokeGradient,
} from 'ooxml-core/visio/ui';
import { safeColor, svgElement, matrix, uniqueId } from './render-svg';
import { setAttributes } from './render-effects';
import { toneFilter } from './render-image';
import type { RenderResources } from './render-resources';
export function fillPaint(
	style: Pick<VisioStyle, 'fill' | 'fillPattern' | 'fillGradient'>,
	defs: SVGDefsElement,
	resources: RenderResources,
	world: VisioMatrix,
	pageHeight: number,
): string {
	if (style.fillPattern) {
		const paint = style.fillPattern,
			pattern = svgElement('pattern');
		pattern.id = uniqueId('visio-fill');
		pattern.setAttribute('data-office-pattern', 'image');
		pattern.setAttribute('patternUnits', 'userSpaceOnUse');
		pattern.setAttribute('width', String(paint.width));
		pattern.setAttribute('height', String(paint.height));
		pattern.setAttribute('viewBox', '0 0 64 64');
		if (paint.place) pattern.setAttribute('preserveAspectRatio', 'none');
		const transform = paint.place
			? composeVisioTransform(paint.place, [1, 0, 0, -1, 0, paint.height])
			: visioFillPatternTransform(world, pageHeight);
		if (transform) pattern.setAttribute('patternTransform', matrix(transform));
		const node = svgElement(resources.portable ? 'use' : 'image');
		const url = resources.imageUrl(paint);
		if (resources.portable) node.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', url);
		else node.setAttribute('href', url);
		node.setAttribute('width', '64');
		node.setAttribute('height', '64');
		if (!paint.place) node.setAttribute('image-rendering', 'optimizeSpeed');
		node.setAttribute('preserveAspectRatio', 'none');
		const filter = paint.place && toneFilter(paint);
		if (filter) {
			defs.append(filter);
			node.setAttribute('filter', `url(#${filter.id})`);
		}
		// Flip the native top-down tile back into local y-up shape coordinates.
		pattern.append(node);
		defs.append(pattern);
		return `url(#${pattern.id})`;
	}
	if (!style.fillGradient) return safeColor(style.fill, '#fff');
	const paint = style.fillGradient;
	if (paint.type === 'regions') {
		const { stops, interpolation } = paint;
		const pattern = svgElement('pattern');
		pattern.id = uniqueId('visio-fill');
		if (paint.bounds) {
			// Over the width of a line, or upright in a turned shape: not over the box of the path.
			const [x, y, width, height] = paint.bounds;
			pattern.setAttribute('data-regions', '');
			pattern.setAttribute('patternUnits', 'userSpaceOnUse');
			setAttributes(pattern, { x, y, width, height });
			pattern.setAttribute('viewBox', '0 0 1 1');
			pattern.setAttribute('preserveAspectRatio', 'none');
			if (paint.turn) pattern.setAttribute('patternTransform', matrix(paint.turn));
		} else {
			pattern.setAttribute('patternUnits', 'objectBoundingBox');
			pattern.setAttribute('patternContentUnits', 'objectBoundingBox');
			pattern.setAttribute('width', '1');
			pattern.setAttribute('height', '1');
		}
		const shapeCoordinates = paint.coordinateSpace === 'shape';
		for (const region of paint.regions) {
			const path = svgElement('path');
			// Shared triangle edges must not expose antialiased transparent seams.
			path.setAttribute('shape-rendering', 'crispEdges');
			path.setAttribute(
				'd',
				region.points
					.map((point, index) => `${index ? 'L' : 'M'} ${point[0]} ${point[1]}`)
					.join(' ') + ' z',
			);
			path.setAttribute(
				'fill',
				gradientPaint(
					{
						type: 'linear',
						start: shapeCoordinates ? region.start : [0, 0],
						end: shapeCoordinates ? region.end : [1, 0],
						stops,
						...(interpolation && { interpolation }),
					},
					defs,
					resources,
					!shapeCoordinates,
					// The angle is clockwise in the picture, and the shape counts up from below.
					shapeCoordinates ? undefined : -region.angle,
				),
			);
			pattern.append(path);
		}
		defs.append(pattern);
		return `url(#${pattern.id})`;
	}
	return gradientPaint(paint, defs, resources);
}

export function linePaint(
	style: VisioStyle,
	defs: SVGDefsElement,
	resources: RenderResources,
	world: VisioMatrix,
	pageHeight: number,
	size: readonly [number, number],
): string {
	const gradient = visioStrokeGradient(
		style.lineGradient,
		style.lineWidth,
		size,
		style.lineCap,
		visioArrowReach(style),
	);
	if (!gradient) return safeColor(style.lineColor);
	return fillPaint(
		{ fill: style.lineColor, fillGradient: gradient },
		defs,
		resources,
		world,
		pageHeight,
	);
}

/** The gradient of the arrowheads of a line: beside a fill gradient the line leaves out its width, and they do not. */
export function arrowPaint(
	stroke: string,
	style: VisioStyle,
	...page: DropFirst<Parameters<typeof linePaint>>
): string | undefined {
	if (!style.lineGradient?.inside) return style.lineGradient && stroke;
	const { inside: _, ...lineGradient } = style.lineGradient;
	return linePaint({ ...style, lineGradient }, ...page);
}
type DropFirst<T extends unknown[]> = T extends [unknown, ...infer Rest] ? Rest : never;

/** All gradient kinds share the existing stop, color and alpha serialization. Equal ones are written once. */
function gradientPaint(
	paint: VisioLinearGradient | VisioRadialGradient,
	defs: SVGDefsElement,
	resources: RenderResources,
	normalized = false,
	rotation?: number,
): string {
	const sampled = paint.interpolation === 'sigma-gamma22';
	const reflects = paint.type === 'linear' && paint.inside;
	if (paint.type === 'linear') {
		normalized ||= paint.boundingBoxAngle !== undefined;
		rotation ??= paint.boundingBoxAngle;
	}
	const place =
		paint.type === 'radial'
			? ['r', paint.coordinateSpace, ...paint.center, paint.radius, paint.radiusY]
			: ['l', normalized, ...paint.start, ...paint.end, rotation];
	const colors = sampled
		? [visioSampledStopsKey(paint)]
		: paint.stops.map((stop) => `${stop.offset},${safeColor(stop.color)},${stop.opacity}`);
	const dedupKey = [...place, reflects, sampled, ...colors].join('|');
	const cached = resources.cachedGradient(dedupKey);
	if (cached) return cached;
	const gradient = svgElement(paint.type === 'radial' ? 'radialGradient' : 'linearGradient');
	gradient.id = uniqueId('visio-fill');
	if (paint.type === 'radial') {
		gradient.setAttribute(
			'gradientUnits',
			paint.coordinateSpace === 'local' ? 'userSpaceOnUse' : 'objectBoundingBox',
		);
		gradient.setAttribute('cx', String(paint.center[0]));
		gradient.setAttribute('cy', String(paint.center[1]));
		gradient.setAttribute('r', String(paint.radius));
		if (paint.radiusY !== undefined && paint.radiusY !== paint.radius) {
			const [x, y] = paint.center;
			const ratio = paint.radiusY / paint.radius;
			gradient.setAttribute(
				'gradientTransform',
				`translate(${x} ${y}) scale(1 ${ratio}) translate(${-x} ${-y})`,
			);
		}
	} else {
		gradient.setAttribute('gradientUnits', normalized ? 'objectBoundingBox' : 'userSpaceOnUse');
		gradient.setAttribute('x1', String(paint.start[0]));
		gradient.setAttribute('y1', String(paint.start[1]));
		gradient.setAttribute('x2', String(paint.end[0]));
		gradient.setAttribute('y2', String(paint.end[1]));
		if (rotation !== undefined)
			gradient.setAttribute('gradientTransform', `rotate(${rotation} 0.5 0.5)`);
	}
	if (reflects) gradient.setAttribute('spreadMethod', 'reflect');
	if (sampled) {
		const list = sampledStops(paint, defs, resources);
		if (resources.portable)
			gradient.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', list);
		else gradient.setAttribute('href', list);
	} else appendStops(gradient, paint);
	defs.append(gradient);
	const paintUrl = `url(#${gradient.id})`;
	resources.rememberGradient(dedupKey, paintUrl);
	return paintUrl;
}

/** The sampled colors of `paint`, written once for all gradients that blend the same two colors. */
function sampledStops(
	paint: VisioGradientPaint,
	defs: SVGDefsElement,
	resources: RenderResources,
): string {
	const key = `stops|${visioSampledStopsKey(paint)}`;
	const cached = resources.cachedGradient(key);
	if (cached) return cached;
	const list = svgElement('linearGradient');
	list.id = uniqueId('visio-stops');
	appendStops(list, paint);
	defs.append(list);
	const reference = `#${list.id}`;
	resources.rememberGradient(key, reference);
	return reference;
}

function appendStops(gradient: SVGElement, paint: VisioGradientPaint): void {
	const stops = visioRenderedGradientStops(paint);
	const same = (a: (typeof stops)[number], b: (typeof stops)[number] | undefined) =>
		a.color === b?.color && a.opacity === b.opacity;
	for (const [index, color] of stops.entries()) {
		// Between two stops of its own color a stop changes nothing. Sampled lists are full of them.
		if (same(color, stops[index - 1]) && same(color, stops[index + 1])) continue;
		const stop = svgElement('stop');
		stop.setAttribute('offset', String(color.offset));
		stop.setAttribute('stop-color', safeColor(color.color));
		stop.setAttribute('stop-opacity', String(color.opacity));
		gradient.append(stop);
	}
}
