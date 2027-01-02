import { composeAffine, IDENTITY_AFFINE } from '../../geometry/affine';
import { invertAffine, transformAffinePoint } from '../../geometry/affine-point';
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
	/** A `repeat` or `reflect` spread that is painted as `pad`. */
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

/**
 * Whether a shading paints every point: one without a length, or with its focus outside its circle,
 * leaves some or all of them out.
 */
export function coversPlane(
	{ kind, coords }: PdfShading,
	matrices: readonly PdfSceneMatrix[],
): boolean {
	// From one point to another, or from a circle (x, y, radius) to another.
	const [a = 0, b = 0, c = 0, d = 0, e = 0, f = 0] = coords;
	const whole =
		kind === 'axial' ? Math.hypot(c - a, d - b) > 0 : c >= 0 && Math.hypot(d - a, e - b) + c < f;
	return whole && !!invertAffine(matrices.reduce(composeAffine, IDENTITY_AFFINE));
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

type Stops = PdfShading['stops'];
type Bounds = [number, number, number, number];

/** Most stops one repeating gradient is written out into. */
const MAX_SPREAD_STOPS = 8192;

/** What the repeating gradients of one drawing may still be written out into. */
export class SpreadBudget {
	stops = 200_000;
	/** How far the outline that is painted reaches past the bounds of its path. */
	margin = 0;
}

/** Outside its stops a gradient has the colour of the nearest one, which a PDF function has to be told. */
function wholeRange(stops: Stops): Stops {
	const [first, last] = [stops[0]!, stops.at(-1)!];
	return [
		...(first.offset > 0 ? [{ ...first, offset: 0 }] : []),
		...stops,
		...(last.offset < 1 ? [{ ...last, offset: 1 }] : []),
	];
}

/**
 * A linear gradient that repeats, written out over `bounds`, since a PDF shading only extends its
 * end colours. `undefined` when that would take too many stops.
 */
function unrolled(
	{ coords, stops }: PdfShading,
	matrices: readonly PdfSceneMatrix[],
	bounds: Bounds,
	mirrored: boolean,
	budget: SpreadBudget,
): Pick<PdfShading, 'coords' | 'stops'> | undefined {
	const inverse = invertAffine(matrices.reduce(composeAffine, IDENTITY_AFFINE));
	const [x1, y1, x2, y2] = coords as Bounds;
	const [dx, dy] = [x2 - x1, y2 - y1];
	const square = dx * dx + dy * dy;
	if (!inverse || !(square > 0)) return undefined;
	const { margin } = budget;
	const [left, top] = [bounds[0] - margin, bounds[1] - margin];
	const periods = [left, left + bounds[2] + 2 * margin].flatMap((x) =>
		[top, top + bounds[3] + 2 * margin].map((y) => {
			const at = transformAffinePoint(inverse, x, y);
			return ((at.x - x1) * dx + (at.y - y1) * dy) / square;
		}),
	);
	const first = Math.floor(Math.min(...periods));
	const count = Math.max(1, Math.ceil(Math.max(...periods)) - first);
	const total = count * stops.length;
	if (!(total <= MAX_SPREAD_STOPS && total <= budget.stops)) return undefined;
	budget.stops -= total;
	const back = mirrored
		? stops.map((stop) => ({ ...stop, offset: 1 - stop.offset })).reverse()
		: stops;
	const out: Stops[number][] = [];
	for (let period = 0; period < count; period++)
		for (const stop of (first + period) % 2 ? back : stops) {
			const offset = (period + stop.offset) / count;
			const before = out.at(-1);
			const { r, g, b, a } = stop;
			// Where two periods meet in one colour, one stop is enough.
			if (
				before?.offset === offset &&
				before.r === r &&
				before.g === g &&
				before.b === b &&
				before.a === a
			)
				continue;
			out.push({ ...stop, offset });
		}
	const end = first + count;
	return {
		coords: [x1 + dx * first, y1 + dy * first, x1 + dx * end, y1 + dy * end],
		stops: out,
	};
}

/**
 * The gradient as a shading for a path with `bounds`; `undefined` when it cannot be drawn. With a
 * `budget` a linear gradient that repeats is written out.
 */
export function gradientPaint(
	gradient: Element,
	bounds: [number, number, number, number] | undefined,
	resolve: ElementLookup,
	budget?: SpreadBudget,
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
	let shading: PdfShading =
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
	shading.stops = wholeRange(shading.stops);
	const spread = shared('spreadMethod');
	const spreads = spread === 'repeat' || spread === 'reflect';
	const written =
		spreads && budget && bounds && shading.kind === 'axial'
			? unrolled(shading, matrices, bounds, spread === 'reflect', budget)
			: undefined;
	if (written) shading = { ...shading, ...written };
	const variableOpacity = opacities.some((value) => value !== opacities[0]);
	if (variableOpacity && bounds && bounds[2] > 0 && bounds[3] > 0)
		shading.opacityMask = { bounds, matrices };
	return {
		shading,
		matrices,
		opacity: shading.opacityMask
			? 1
			: opacities.reduce((sum, value) => sum + value, 0) / opacities.length,
		variableOpacity,
		spreadApproximated: spreads && !written,
	};
}
