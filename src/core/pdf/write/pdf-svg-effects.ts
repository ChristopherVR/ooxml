/**
 * Shape effects for the SVG to PDF converter: the filter `appendShapeEffectFilter` writes (outer and
 * inner shadow, glow, soft edges) and the masked, optionally blurred copy `appendShapeReflection`
 * writes. PDF has no filters, so what is blurred is rasterised at a resolution set by the blur and
 * painted as a picture or used as a soft mask; the shape itself stays vector. DOM-free.
 */
import {
	coverParts,
	drawSilhouettePicture,
	emptyRaster,
	rasterBytes,
	rasterPicture,
	type CoverageRaster,
	type SilhouettePart,
} from './pdf-blur-mask';
import { invertAffine, transformAffinePoint } from '../../geometry/affine-point';
import { gaussianBlur, morphology } from './pdf-raster';
import { childElements } from './pdf-svg-dom';
import { gradientPaint, isGradient, type GradientPaint } from './pdf-svg-gradient';
import {
	cast,
	collect,
	compose,
	emptyCollected,
	type Collected,
	type CollectContext,
	shadowMatrix,
	type PartPaint,
	type ShadowPlace,
} from './pdf-svg-shadow';
import { number, parseColor, PdfFallback, urlId, type Rgba } from './pdf-svg-style';
import type { PdfSoftMask, PdfVectorPage } from './pdf-vector';

const IDENTITY = [1, 0, 0, 1, 0, 0] as const;

interface ShadowEffect extends ShadowPlace {
	kind: 'outer' | 'inner';
	sigma: number;
	color: Rgba;
}
type ShapeEffect =
	| ShadowEffect
	| { kind: 'glow'; spread: number; sigma: number; color: Rgba }
	| { kind: 'soft'; spread: number; sigma: number };

const MAX_EFFECTS = 16;

const flood = (element: Element | undefined): Rgba | undefined => {
	const color = parseColor(element?.getAttribute('flood-color') ?? '#000000');
	return color
		? { ...color, a: color.a * number(element?.getAttribute('flood-opacity') ?? null, 1) }
		: undefined;
};

/**
 * The effects of a filter `appendShapeEffectFilter` wrote, in order, or `undefined` for a filter
 * with any other chain of primitives.
 */
export function readShapeEffects(filter: Element | undefined): ShapeEffect[] | undefined {
	if (filter?.localName !== 'filter') return undefined;
	const nodes = childElements(filter);
	const effects: ShapeEffect[] = [];
	const names = (at: number, count: number) =>
		nodes
			.slice(at, at + count)
			.map((node) => node.localName)
			.join(' ');
	const value = (at: number, name: string) => number(nodes[at]?.getAttribute(name) ?? null, 0);
	let at = 0;
	while (at < nodes.length) {
		if (effects.length >= MAX_EFFECTS) return undefined;
		const operator = nodes[at]!.getAttribute('operator');
		if (names(at, 1) === 'feDropShadow') {
			const color = flood(nodes[at]);
			if (!color) return undefined;
			effects.push({
				kind: 'outer',
				dx: value(at, 'dx'),
				dy: value(at, 'dy'),
				sigma: value(at, 'stdDeviation'),
				color,
				...shadowMatrix(nodes[at]!),
			});
			at += 1;
		} else if (
			names(at, 6) === 'feOffset feGaussianBlur feComposite feFlood feComposite feComposite'
		) {
			const color = flood(nodes[at + 3]);
			if (!color) return undefined;
			effects.push({
				kind: 'inner',
				dx: value(at, 'dx'),
				dy: value(at, 'dy'),
				sigma: value(at + 1, 'stdDeviation'),
				color,
			});
			at += 6;
		} else if (
			operator === 'dilate' &&
			names(at, 5) === 'feMorphology feGaussianBlur feFlood feComposite feMerge'
		) {
			const color = flood(nodes[at + 2]);
			if (!color) return undefined;
			effects.push({
				kind: 'glow',
				spread: value(at, 'radius'),
				sigma: value(at + 1, 'stdDeviation'),
				color,
			});
			at += 5;
		} else if (operator === 'erode' && names(at, 3) === 'feMorphology feGaussianBlur feComposite') {
			effects.push({
				kind: 'soft',
				spread: value(at, 'radius'),
				sigma: value(at + 1, 'stdDeviation'),
			});
			at += 3;
		} else if (
			names(at, 4) === 'feComponentTransfer feMorphology feGaussianBlur feComposite' &&
			nodes[at + 1]!.getAttribute('operator') === 'erode'
		) {
			// The transfer only makes a see-through silhouette opaque, which the coverage here is.
			at += 1;
		} else return undefined;
	}
	return effects.length ? effects : undefined;
}

/** What the element covers, or `undefined` when part of it cannot be read as an outline. */
function read(element: Element, context: CollectContext): Collected | undefined {
	const collected = emptyCollected();
	try {
		return collect(element, IDENTITY, collected, 1, context) ? collected : undefined;
	} catch (error) {
		// What the effect cannot read, the caller's own drawing reports.
		if (error instanceof PdfFallback) return undefined;
		throw error;
	}
}

const pixels = (raster: CoverageRaster, length: number) => length / raster.pixel;
const box = (raster: CoverageRaster) => ({
	x: raster.left,
	y: raster.top,
	width: raster.width * raster.pixel,
	height: raster.height * raster.pixel,
});

/** The parts' coverage grown (or, below zero, shrunk) by `spread` and blurred. */
function softened(
	parts: readonly SilhouettePart[],
	spread: number,
	sigma: number,
): CoverageRaster | undefined {
	// The spread is applied in whole pixels, so a pixel is a small part of it.
	const detail = Math.min(sigma / 3, spread ? Math.abs(spread) / 8 : Infinity);
	const raster = emptyRaster(parts, Math.max(0, spread) + 3 * sigma, detail);
	if (!raster || !coverParts(raster, parts)) return undefined;
	const { data, width, height } = raster;
	morphology(
		data,
		width,
		height,
		pixels(raster, Math.abs(spread)),
		spread < 0 ? 'erode' : 'dilate',
	);
	gaussianBlur(data, width, height, pixels(raster, sigma));
	return raster;
}

/** The band an inner shadow darkens: inside the outline, outside its shifted, blurred copy. */
function innerBand(
	parts: readonly SilhouettePart[],
	effect: ShadowEffect,
): CoverageRaster | undefined {
	// Sampled finely: the band's outer edge is the shape's own sharp edge.
	const raster = emptyRaster(parts, 1, 0);
	if (!raster || !coverParts(raster, parts)) return undefined;
	const hole: CoverageRaster = { ...raster, data: new Float32Array(raster.data.length) };
	coverParts(hole, cast(parts, effect));
	gaussianBlur(hole.data, raster.width, raster.height, pixels(raster, effect.sigma));
	for (let index = 0; index < raster.data.length; index++)
		raster.data[index] = raster.data[index]! * (1 - Math.min(1, hole.data[index]!));
	return raster;
}

/**
 * Draws an element with its shape effects; `draw` paints the element itself. Returns false, with
 * nothing painted, when the element holds something the effects cannot follow.
 */
export function paintShapeEffectChain(
	page: PdfVectorPage,
	element: Element,
	effects: readonly ShapeEffect[],
	opacity: number,
	context: CollectContext,
	draw: () => void,
): boolean {
	const collected = read(element, context);
	if (!collected?.parts.length) return false;
	const { parts } = collected;
	const picture = (raster: CoverageRaster | undefined, color: Rgba) => {
		if (raster) drawSilhouettePicture(page, rasterPicture(raster, color), color.a * opacity);
	};
	const paint = (count: number): void => {
		const effect = effects[count - 1];
		if (!effect) return draw();
		if (effect.kind === 'soft') {
			const mask = softened(parts, -effect.spread, effect.sigma);
			if (!mask) return;
			const area = box(mask);
			const image = {
				width: mask.width,
				height: mask.height,
				data: rasterBytes(mask.data),
				colorSpace: 'DeviceGray' as const,
			};
			page.maskedGroup([area.x, area.y, area.width, area.height], { image, ...area }, () =>
				paint(count - 1),
			);
			return;
		}
		if (effect.kind === 'outer')
			picture(softened(cast(parts, effect), 0, effect.sigma), effect.color);
		else if (effect.kind === 'glow')
			picture(softened(parts, effect.spread, effect.sigma), effect.color);
		paint(count - 1);
		if (effect.kind === 'inner') picture(innerBand(parts, effect), effect.color);
	};
	paint(effects.length);
	return true;
}

/** Red, green, blue and opacity of a gradient at offset `t`. */
function gradientColor(stops: GradientPaint['shading']['stops'], t: number): number[] {
	const last = stops.findIndex((stop) => stop.offset >= t);
	const b = stops[last < 0 ? stops.length - 1 : last]!;
	const a = last > 0 ? stops[last - 1]! : b;
	const part = b.offset > a.offset ? (t - a.offset) / (b.offset - a.offset) : 1;
	const mix = (from: number, to: number) => from + (to - from) * Math.max(0, Math.min(1, part));
	return [mix(a.r, b.r), mix(a.g, b.g), mix(a.b, b.b), mix(a.a ?? 1, b.a ?? 1)];
}

/** The colour of a paint at a point of the part's own space, or `undefined` when unreadable. */
function sampler(paint: PartPaint): ((x: number, y: number) => number[]) | undefined {
	if (!paint || paint === 'other') return undefined;
	if (!('shading' in paint)) {
		const flat = [paint.r, paint.g, paint.b, paint.a];
		return () => flat;
	}
	const { shading } = paint;
	const inverse = invertAffine(paint.matrices.reduce<readonly number[]>(compose, IDENTITY));
	if (!inverse) return undefined;
	const [x0 = 0, y0 = 0, p2 = 0, p3 = 0, p4 = 0, r1 = 0] = shading.coords;
	if (shading.kind === 'axial') {
		const [dx, dy] = [p2 - x0, p3 - y0];
		const length = dx * dx + dy * dy || 1;
		return (x, y) => {
			const point = transformAffinePoint(inverse, x, y);
			return gradientColor(shading.stops, ((point.x - x0) * dx + (point.y - y0) * dy) / length);
		};
	}
	// Only gradients that share one centre are a plain function of the distance.
	if (x0 !== p3 || y0 !== p4 || p2 !== 0 || !(r1 > 0)) return undefined;
	return (x, y) => {
		const point = transformAffinePoint(inverse, x, y);
		return gradientColor(shading.stops, Math.hypot(point.x - x0, point.y - y0) / r1);
	};
}

const holdsFilter = (element: Element): boolean =>
	childElements(element).some((child) => child.hasAttribute('filter') || holdsFilter(child));

/**
 * Paints a blurred copy of an element of several flat or gradient colours as one picture. Returns
 * false, with nothing painted, when it holds pictures, patterns, text without outlines or effects.
 */
export function paintBlurredCopy(
	page: PdfVectorPage,
	element: Element,
	sigma: number,
	opacity: number,
	context: CollectContext,
): boolean {
	const collected = holdsFilter(element) ? undefined : read(element, context);
	if (!collected || collected.standardText.length) return false;
	const raster = emptyRaster(collected.parts, 3 * sigma, sigma / 3);
	if (!raster) return true;
	const { width, height, left, top, pixel } = raster;
	// Premultiplied red, green, blue and opacity.
	const planes = [0, 1, 2, 3].map(() => new Float32Array(width * height));
	for (const [index, part] of collected.parts.entries()) {
		const inverse = invertAffine(part.matrix ?? IDENTITY);
		if (!inverse) return false;
		const { segments, matrix = IDENTITY, fill, stroke } = part;
		const paints = collected.paints[index];
		const layers: [SilhouettePart, PartPaint][] = [];
		if (fill) layers.push([{ segments, matrix, fill }, paints?.fill]);
		if (stroke) layers.push([{ segments, matrix, stroke }, paints?.stroke]);
		for (const [layer, paint] of layers) {
			const color = sampler(paint);
			if (!color) return false;
			const cover: CoverageRaster = { ...raster, data: new Float32Array(width * height) };
			coverParts(cover, [layer]);
			for (let at = 0; at < cover.data.length; at++) {
				if (!cover.data[at]) continue;
				const point = transformAffinePoint(
					inverse,
					left + ((at % width) + 0.5) * pixel,
					top + (Math.floor(at / width) + 0.5) * pixel,
				);
				const sample = color(point.x, point.y);
				const alpha = cover.data[at]! * sample[3]!;
				for (let plane = 0; plane < 4; plane++)
					planes[plane]![at] =
						planes[plane]![at]! * (1 - alpha) + alpha * (plane < 3 ? sample[plane]! : 1);
			}
		}
	}
	for (const plane of planes) gaussianBlur(plane, width, height, sigma / pixel);
	const alpha = planes[3]!;
	const rgb = new Float32Array(width * height * 3);
	for (let at = 0; at < alpha.length; at++)
		for (let plane = 0; plane < 3; plane++)
			rgb[at * 3 + plane] = alpha[at]! > 1e-4 ? planes[plane]![at]! / alpha[at]! : 0;
	drawSilhouettePicture(
		page,
		{
			resource: { width, height, data: rasterBytes(rgb), alpha: { data: rasterBytes(alpha) } },
			...box(raster),
		},
		opacity,
	);
	return true;
}

/**
 * The soft mask of an SVG `<mask>` holding one rectangle filled with a gradient of opacities (a
 * fading reflection), with the area it shows; `undefined` for any other mask.
 */
export function readFadeMask(
	mask: Element | undefined,
	resolve: NonNullable<CollectContext['resolve']>,
): { box: [number, number, number, number]; mask: PdfSoftMask } | undefined {
	if (mask?.localName !== 'mask' || mask.getAttribute('maskUnits') !== 'userSpaceOnUse')
		return undefined;
	const [rect, extra] = childElements(mask);
	if (rect?.localName !== 'rect' || extra || rect.hasAttribute('transform')) return undefined;
	const gradient = resolve(urlId(rect.getAttribute('fill')));
	if (!isGradient(gradient)) return undefined;
	const side = (name: string) => number(rect.getAttribute(name), 0);
	const area: [number, number, number, number] = [
		side('x'),
		side('y'),
		side('width'),
		side('height'),
	];
	const paint = area[2] > 0 && area[3] > 0 ? gradientPaint(gradient, area, resolve) : undefined;
	if (!paint) return undefined;
	// An alpha mask shows by the stops' opacity, a luminance one (the SVG default) by brightness too.
	const alpha = /mask-type\s*:\s*alpha/.test(mask.getAttribute('style') ?? '');
	const stops = paint.shading.stops.map((stop) => ({
		...stop,
		a: (stop.a ?? 1) * (alpha ? 1 : 0.2126 * stop.r + 0.7152 * stop.g + 0.0722 * stop.b),
	}));
	return { box: area, mask: { shading: { ...paint.shading, stops }, matrices: paint.matrices } };
}
