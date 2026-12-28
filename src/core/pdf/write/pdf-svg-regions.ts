/**
 * An SVG `<pattern>` that fills the bounding box once with adjoining regions, each in a flat colour
 * or a gradient of its own (Visio's rectangular and path gradients). PDF has no such paint: a fill
 * is drawn as one clipped shading per region, and an outline takes the same drawing as a tile.
 * Loaded only for a drawing that has such a pattern (`loadSvgRegions`).
 */
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { mapShading, type PdfPathPaintOptions } from './pdf-drawing';
import { pathOperators, parsePath, type PathSegment } from './pdf-path';
import { childElements } from './pdf-svg-dom';
import { gradientPaint, isGradient, pathBounds, type GradientPaint } from './pdf-svg-gradient';
import { number, parseColor, parseTransform, urlId } from './pdf-svg-style';
import { PdfVectorPage, type PdfShading } from './pdf-vector';

type Point = readonly [x: number, y: number];

interface Region {
	points: Point[];
	paint: GradientPaint;
}

export interface RegionPaint {
	regions: Region[];
	/** Where the regions lie in user space, once per repetition that reaches the shape. */
	placements: AffineMatrix[];
	/** The opacity every colour shares; `undefined` when they differ (the shadings then carry it). */
	opacity: number | undefined;
	/** A region's gradient repeats or reflects, and is painted once. */
	spreadApproximated: boolean;
}

/** More regions than any Office gradient has; past this the caller falls back. */
const MAX_REGIONS = 1024;
/** How far, in points, a region reaches under its neighbours so no seam shows between them. */
const BLEED = 0.35;

/** Corners of a closed polygon; `undefined` for curves and more than one contour. */
function polygon(segments: readonly PathSegment[] | undefined): Point[] | undefined {
	const points: Point[] = [];
	for (const [index, segment] of (segments ?? []).entries()) {
		if (segment.t === 'Z') continue;
		if (segment.t === 'C' || (segment.t === 'M') !== (index === 0)) return undefined;
		points.push([segment.x, segment.y]);
	}
	return points.length >= 3 ? points : undefined;
}

/** A flat colour as the shading of one colour, so every region is painted the same way. */
function flatPaint(value: string | null): GradientPaint | undefined {
	const color = parseColor(value ?? '#000000');
	if (!color) return undefined;
	const { a, ...rgb } = color;
	const stops = [0, 1].map((offset) => ({ offset, ...rgb, a }));
	return {
		shading: { kind: 'axial', coords: [0, 0, 1, 0], stops },
		matrices: [],
		opacity: a,
		variableOpacity: false,
		spreadApproximated: false,
	};
}

/** Repetitions of a tile from `start` of length `size` that reach into [low, low + span]. */
function repetitions(start: number, size: number, low: number, span: number): number[] {
	const slack = Math.abs(size) * 1e-6;
	const near = Math.min(start, start + size);
	const length = Math.abs(size);
	const first = Math.floor((low + slack - near) / length);
	const last = Math.ceil((low + span - slack - near) / length) - 1;
	return Array.from({ length: Math.max(0, last - first + 1) }, (_, index) => first + index);
}

/** Whether a pattern fills the box of a path once. */
const coversBox = (pattern: Element): boolean =>
	pattern.localName === 'pattern' &&
	pattern.getAttribute('patternUnits') === 'objectBoundingBox' &&
	pattern.getAttribute('patternContentUnits') === 'objectBoundingBox' &&
	number(pattern.getAttribute('width')) === 1 &&
	number(pattern.getAttribute('height')) === 1 &&
	!['x', 'y', 'viewBox', 'href', 'xlink:href'].some((name) => pattern.hasAttribute(name));

/** The regions of `pattern` for a path with `bounds`; `undefined` when it is another pattern. */
export function regionPaint(
	pattern: Element | undefined,
	bounds: readonly [number, number, number, number] | undefined,
	resolve: (id: string | undefined) => Element | undefined,
): RegionPaint | undefined {
	// Its own place in user space, once, over all that it paints.
	const placed = pattern?.localName === 'pattern' && pattern.hasAttribute('data-regions');
	if (!pattern || (!placed && !coversBox(pattern)) || !bounds) return undefined;
	// SVG paints nothing with a bounding-box pattern on a shape without an area (a straight line).
	if (!placed && !(bounds[2] > 0 && bounds[3] > 0))
		return { regions: [], placements: [], opacity: 1, spreadApproximated: false };
	const children = childElements(pattern);
	if (!children.length || children.length > MAX_REGIONS) return undefined;
	const regions: Region[] = [];
	for (const child of children) {
		const attributes = ['transform', 'opacity', 'fill-opacity', 'stroke', 'filter', 'clip-path'];
		if (child.localName !== 'path' || attributes.some((name) => child.hasAttribute(name)))
			return undefined;
		const segments = parsePath(child.getAttribute('d') ?? '');
		const points = polygon(segments);
		if (!points) return undefined;
		const fill = child.getAttribute('fill');
		const id = urlId(fill);
		const gradient = id ? resolve(id) : undefined;
		const box = pathBounds(segments!);
		// A region without an area paints nothing.
		if (!box || !(box[2] > 0 && box[3] > 0)) continue;
		const paint = isGradient(gradient)
			? gradientPaint(gradient, box, resolve)
			: id
				? undefined
				: flatPaint(fill);
		if (!paint) return undefined;
		regions.push({ points, paint });
	}
	// The tile lies on the bounding box and is then moved by the pattern's own transform.
	const [x, y, width, height] = placed
		? (['x', 'y', 'width', 'height'].map((side) => number(pattern.getAttribute(side))) as [
				...typeof bounds,
			])
		: bounds;
	if (!(width > 0 && height > 0)) return undefined;
	const tile = [
		...parseTransform(pattern.getAttribute('patternTransform')),
		[width, 0, 0, height, x, y] as AffineMatrix,
	].reduce(composeAffine, IDENTITY_AFFINE);
	const [a, b, c, d, e, f] = tile;
	// Turned or resized tiles repeat in a way no Office gradient does.
	const same = (value: number, length: number) =>
		Math.abs(Math.abs(value) - length) <= length * 1e-6;
	if (!placed && (b !== 0 || c !== 0 || !same(a, width) || !same(d, height))) return undefined;
	const placements = placed
		? [tile]
		: repetitions(f, d, y, height).flatMap((row) =>
				repetitions(e, a, x, width).map((column): AffineMatrix => [
					a,
					0,
					0,
					d,
					e + column * width,
					f + row * height,
				]),
			);
	const opacities = regions.flatMap(({ paint }) => paint.shading.stops.map((stop) => stop.a ?? 1));
	if (!opacities.length) opacities.push(1);
	return {
		regions,
		placements,
		opacity: opacities.every((value) => value === opacities[0]) ? opacities[0] : undefined,
		spreadApproximated: regions.some(({ paint }) => paint.spreadApproximated),
	};
}

/** `points` grown by `bleed` on every side: each edge moved outwards, with cut corners. */
function grown(points: readonly Point[], bleed: number): Point[] {
	let area = 0;
	for (const [index, [x, y]] of points.entries()) {
		const [nextX, nextY] = points[(index + 1) % points.length]!;
		area += x * nextY - nextX * y;
	}
	const side = area < 0 ? -bleed : bleed;
	return points.flatMap(([x, y], index): Point[] => {
		const [nextX, nextY] = points[(index + 1) % points.length]!;
		const length = Math.hypot(nextX - x, nextY - y);
		if (!length) return [];
		const dx = ((nextY - y) / length) * side;
		const dy = ((x - nextX) / length) * side;
		return [
			[x + dx, y + dy],
			[nextX + dx, nextY + dy],
		];
	});
}

/**
 * Paints the regions in the current space, one clipped shading each. Regions of one opacity reach
 * a little under each other and are painted opaque, so the caller applies `opacity` to the whole.
 */
function paintRegions(
	page: PdfVectorPage,
	{ regions, opacity }: RegionPaint,
	placement: AffineMatrix,
	bleed: number,
	options?: PdfPathPaintOptions,
): void {
	const [a, b, c, d, e, f] = placement;
	for (const { points, paint } of regions) {
		const corners = points.map(([x, y]): Point => [a * x + c * y + e, b * x + d * y + f]);
		const outline = opacity === undefined ? corners : grown(corners, bleed);
		page.save();
		for (const operator of pathOperators([
			...outline.map(([x, y], index): PathSegment => ({ t: index ? 'L' : 'M', x, y })),
			{ t: 'Z' },
		]))
			page.op(operator);
		page.op('W n');
		// Without a mask, a region that differs from the others only has one opacity of its own.
		if (opacity === undefined && !paint.shading.opacityMask && paint.opacity < 1)
			page.alpha(paint.opacity);
		page.concat(placement);
		page.paintShading(mapShading(paint.shading, options), paint.matrices);
		page.restore();
	}
}

/** The bleed in the units of `page`'s current space. */
function regionBleed(page: PdfVectorPage): number {
	const [a, b, c, d] = page.currentTransform();
	const scale = Math.sqrt(Math.abs(a * d - b * c));
	return scale > 0 ? BLEED / scale : 0;
}

/** A mask of one opacity, for a group whose overlapping parts must not add up. */
const constantMask = (opacity: number): { shading: PdfShading; matrices: AffineMatrix[] } => ({
	shading: {
		kind: 'axial',
		coords: [0, 0, 1, 0],
		stops: [0, 1].map((offset) => ({ offset, r: 0, g: 0, b: 0, a: opacity })),
	},
	matrices: [],
});

/** Fills a path of the current space with the regions of `paint`. */
export function fillRegions(
	page: PdfVectorPage,
	paint: RegionPaint,
	path: {
		segments: readonly PathSegment[];
		bounds: [number, number, number, number];
		evenOdd: boolean;
		opacity: number;
	},
	options?: PdfPathPaintOptions,
): void {
	const asked = path.opacity * (paint.opacity ?? 1);
	const alpha = options?.mapOpacity?.(asked) ?? asked;
	if (!(alpha > 0) || !paint.regions.length) return;
	const draw = () => {
		const bleed = regionBleed(page);
		page.save();
		for (const operator of pathOperators(path.segments)) page.op(operator);
		page.op(path.evenOdd ? 'W* n' : 'W n');
		for (const placement of paint.placements) paintRegions(page, paint, placement, bleed, options);
		page.restore();
	};
	// The regions overlap a little, so their opacity is that of the group they form.
	if (alpha < 1) page.maskedGroup(path.bounds, constantMask(alpha), draw);
	else draw();
}

/**
 * What sets the regions as the colour of an outline: a tile that repeats past the bounding box, as
 * in SVG. `undefined` when the shape has no area for one.
 */
export function regionStroke(
	page: PdfVectorPage,
	paint: RegionPaint,
	options?: PdfPathPaintOptions,
): (() => void) | undefined {
	const placement = paint.placements[0];
	if (!placement) return undefined;
	return () => {
		const tile = new PdfVectorPage(1, 1);
		const [a, b, c, d] = placement;
		const size = Math.sqrt(Math.abs(a * d - b * c));
		paintRegions(tile, paint, IDENTITY_AFFINE, regionBleed(page) / size, options);
		page.strokePattern(tile, [placement]);
	};
}
