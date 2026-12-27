import type { PdfSceneMatrix } from './pdf-scene-model';
/**
 * SVG `linearGradient` and `radialGradient` elements as PDF shadings. A shading is painted with
 * `sh` inside the filled path's clip, so it needs no pattern matrix: the matrices below are
 * applied with `cm` first (bounding-box units, then `gradientTransform`).
 */
import type { PdfShading } from './pdf-vector';
import type { PathSegment } from './pdf-path';
import { childElements } from './pdf-svg-dom';
import { hrefOf, number, parseColor, parseTransform } from './pdf-svg-style';

export interface GradientPaint {
	shading: PdfShading;
	/** Matrices to concatenate, in order, before painting the shading. */
	matrices: PdfSceneMatrix[];
	/** Constant opacity outside the shading's optional soft mask. */
	opacity: number;
	/** Whether the stop opacities differ. */
	variableOpacity: boolean;
	/** `repeat` and `reflect` spreads are painted as `pad`. */
	spreadApproximated: boolean;
}

export const isGradient = (element: Element | undefined): element is Element =>
	element?.localName === 'linearGradient' || element?.localName === 'radialGradient';

/** Bounds of a path's points (control points included). */
export function pathBounds(
	segments: readonly PathSegment[],
): [number, number, number, number] | undefined {
	let minX = Infinity,
		minY = Infinity,
		maxX = -Infinity,
		maxY = -Infinity;
	const take = (x: number, y: number) => {
		minX = Math.min(minX, x);
		minY = Math.min(minY, y);
		maxX = Math.max(maxX, x);
		maxY = Math.max(maxY, y);
	};
	for (const segment of segments) {
		if (segment.t === 'M' || segment.t === 'L') take(segment.x, segment.y);
		else if (segment.t === 'C') {
			take(segment.x1, segment.y1);
			take(segment.x2, segment.y2);
			take(segment.x, segment.y);
		}
	}
	return Number.isFinite(minX) ? [minX, minY, maxX - minX, maxY - minY] : undefined;
}

function length(value: string | null, fallback: number, bbox: boolean): number {
	if (value === null) return fallback;
	const parsed = Number.parseFloat(value);
	if (!Number.isFinite(parsed)) return fallback;
	return value.trim().endsWith('%') && bbox ? parsed / 100 : parsed;
}

/** Finds an element of the drawing by its id. */
export type ElementLookup = (id: string | undefined) => Element | undefined;

/** Links followed from one gradient to the next. No Office drawing needs more than one. */
const MAX_LINKS = 16;

/** A gradient and those its `href` leads to, nearest first. A loop or a longer chain leads nowhere. */
function linkedGradients(gradient: Element, resolve: ElementLookup): Element[] {
	const chain = [gradient];
	for (;;) {
		const href = hrefOf(chain.at(-1)!);
		const next = href?.startsWith('#') ? resolve(href.slice(1)) : undefined;
		if (!isGradient(next)) return chain;
		if (chain.includes(next) || chain.length > MAX_LINKS) return [gradient];
		chain.push(next);
	}
}

const ownStops = (gradient: Element) =>
	childElements(gradient).filter((child) => child.localName === 'stop');

/** The stops of a gradient: its own or, without any, those of the gradient its `href` names. */
export function gradientStops(gradient: Element, resolve: ElementLookup): Element[] {
	for (const source of linkedGradients(gradient, resolve)) {
		const stops = ownStops(source);
		if (stops.length) return stops;
	}
	return [];
}

/** The gradient as a shading for a path with `bounds`; `undefined` when it cannot be drawn. */
export function gradientPaint(
	gradient: Element,
	bounds: [number, number, number, number] | undefined,
	resolve: ElementLookup,
): GradientPaint | undefined {
	const chain = linkedGradients(gradient, resolve);
	// What a gradient leaves out it takes from the one it links to; its place only from its own kind.
	const shared = (name: string) =>
		chain.find((link) => link.hasAttribute(name))?.getAttribute(name) ?? null;
	const place = (name: string) =>
		chain
			.find((link) => link.localName === gradient.localName && link.hasAttribute(name))
			?.getAttribute(name) ?? null;
	const units = shared('gradientUnits') !== 'userSpaceOnUse';
	const stops = gradientStops(gradient, resolve)
		.map((stop) => {
			const raw = stop.getAttribute('offset') ?? '0';
			const offset = raw.trim().endsWith('%') ? number(raw) / 100 : number(raw);
			const color = parseColor(stop.getAttribute('stop-color') ?? '#000000') ?? {
				r: 0,
				g: 0,
				b: 0,
				a: 0,
			};
			return {
				offset: Math.min(1, Math.max(0, offset)),
				r: color.r,
				g: color.g,
				b: color.b,
				a: Math.max(0, Math.min(1, color.a * number(stop.getAttribute('stop-opacity'), 1))),
			};
		})
		.sort((a, b) => a.offset - b.offset);
	if (!stops.length) return undefined;
	if (stops.length === 1) stops.push({ ...stops[0]!, offset: 1 });
	const matrices: PdfSceneMatrix[] = [];
	if (units) {
		if (!bounds || !(bounds[2] > 0) || !(bounds[3] > 0)) return undefined;
		matrices.push([bounds[2], 0, 0, bounds[3], bounds[0], bounds[1]]);
	}
	matrices.push(...parseTransform(shared('gradientTransform')));
	const opacities = stops.map((stop) => stop.a);
	const shading: PdfShading =
		gradient.localName === 'linearGradient'
			? {
					kind: 'axial',
					coords: [
						length(place('x1'), 0, units),
						length(place('y1'), 0, units),
						length(place('x2'), units ? 1 : 0, units),
						length(place('y2'), 0, units),
					],
					stops,
				}
			: (() => {
					const cx = length(place('cx'), units ? 0.5 : 0, units);
					const cy = length(place('cy'), units ? 0.5 : 0, units);
					const r = length(place('r'), units ? 0.5 : 0, units);
					return {
						kind: 'radial' as const,
						coords: [
							length(place('fx'), cx, units),
							length(place('fy'), cy, units),
							length(place('fr'), 0, units),
							cx,
							cy,
							r,
						],
						stops,
					};
				})();
	if (shading.kind === 'radial' && !(shading.coords[5]! > 0)) return undefined;
	const variableOpacity = opacities.some((value) => value !== opacities[0]);
	if (variableOpacity && bounds && bounds[2] > 0 && bounds[3] > 0)
		shading.opacityMask = { bounds, matrices };
	const spread = shared('spreadMethod');
	return {
		shading,
		matrices,
		opacity: shading.opacityMask
			? 1
			: opacities.reduce((sum, value) => sum + value, 0) / opacities.length,
		variableOpacity,
		spreadApproximated: spread === 'repeat' || spread === 'reflect',
	};
}
