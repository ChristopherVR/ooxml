/**
 * Soft shadows for the SVG to PDF converter: a Gaussian blur filter on a shadow group (Visio's
 * `data-shadow`, a chart format shadow) and an `feDropShadow` filter on a shape (chart series)
 * are painted as a blurred silhouette (`pdf-blur-mask.ts`) instead of being dropped or drawn
 * hard-edged. A subtree holding pictures that show what is behind them is left to the caller,
 * which reports it.
 */
import { composeAffine } from '../../geometry/affine';
import { paintPdfText } from './pdf-drawing';
import type { SvgLetters } from './pdf-svg-on-demand';
import { drawBlurredSilhouette, type SilhouettePart } from './pdf-blur-mask';
import type { PdfCidFont } from './pdf-cid-font';
import { PdfEmbeddedFont, type PdfFontSet } from './pdf-embedded-font';
import { runOutlines } from './pdf-glyph-outlines';
import { parsePath, type PathSegment } from './pdf-path';
import { readClip } from './pdf-svg-clip';
import { childElements } from './pdf-svg-dom';
import { gradientPaint, isGradient, pathBounds, type GradientPaint } from './pdf-svg-gradient';
import { lineEnds, placedMarkers } from './pdf-svg-line';
import { basicShapePath } from './pdf-svg-shapes';
import {
	inherited,
	hrefOf,
	number,
	parseColor,
	parseTransform,
	PdfFallback,
	resolveCurrentColor,
	urlId,
	type Rgba,
} from './pdf-svg-style';
import { drawSvgText, type SvgFontFamilyMapper } from './pdf-svg-text';
import { PdfVectorPage, type PdfTextSpacing } from './pdf-vector';

/** Where a drop shadow lies: `matrix` replaces the shift for a stretched or skewed one. */
export interface ShadowPlace {
	dx: number;
	dy: number;
	matrix?: number[];
}

/** What a filter does that the converter can paint. */
export type SvgShadowFilter =
	/** `spread` widens the shapes by that much on every side before the blur (a glow). */
	| { kind: 'blur'; sigma: number; spread?: number }
	| ({ kind: 'drop'; sigma: number; color: Rgba } & ShadowPlace);

/** How the element was handled: drawn as its blurred self, given a shadow beneath, or not. */
export type SvgShadowResult = 'replaced' | 'under' | 'none';

const NOT_DRAWN = new Set([
	'defs',
	'title',
	'desc',
	'metadata',
	'clipPath',
	'marker',
	'symbol',
	'linearGradient',
	'radialGradient',
	'filter',
	'mask',
	'style',
]);

const deviation = (value: string | null): number => {
	const values = (value ?? '')
		.trim()
		.split(/[\s,]+/)
		.map(Number)
		.filter((v) => Number.isFinite(v) && v >= 0);
	return values.length ? Math.max(...values) : 0;
};

/** The `data-matrix` of an `feDropShadow` (six numbers), which our own exporters write. */
export function shadowMatrix(drop: Element): Pick<ShadowPlace, 'matrix'> {
	const matrix = drop.getAttribute('data-matrix')?.split(' ').map(Number);
	return matrix?.length === 6 && matrix.every(Number.isFinite) ? { matrix } : {};
}

/** A silhouette moved to where its shadow lies. */
export const cast = (
	parts: readonly SilhouettePart[],
	{ dx, dy, matrix = [1, 0, 0, 1, dx, dy] }: ShadowPlace,
): SilhouettePart[] =>
	parts.map((part) => ({ ...part, matrix: part.matrix ? compose(matrix, part.matrix) : matrix }));

/** The color a filter paints with. */
export const flood = (element: Element): Rgba | null => {
	const color = parseColor(element.getAttribute('flood-color') ?? '#000000');
	return color && { ...color, a: color.a * number(element.getAttribute('flood-opacity'), 1) };
};

/** The filter as a blur or a drop shadow, or `undefined` for anything else. */
export function readShadowFilter(filter: Element | undefined): SvgShadowFilter | undefined {
	if (filter?.localName !== 'filter') return undefined;
	const primitives = childElements(filter);
	const only = primitives.length === 1 ? primitives[0] : undefined;
	if (only?.localName === 'feGaussianBlur') {
		const input = only.getAttribute('in');
		if (input && input !== 'SourceGraphic') return undefined;
		const sigma = deviation(only.getAttribute('stdDeviation'));
		return sigma > 0 ? { kind: 'blur', sigma } : undefined;
	}
	if (
		primitives.length === 2 &&
		primitives[0]!.localName === 'feMorphology' &&
		primitives[0]!.getAttribute('operator') === 'dilate' &&
		primitives[1]!.localName === 'feGaussianBlur'
	) {
		const sigma = deviation(primitives[1]!.getAttribute('stdDeviation'));
		const spread = deviation(primitives[0]!.getAttribute('radius'));
		return sigma > 0 ? { kind: 'blur', sigma, spread } : undefined;
	}
	if (only?.localName === 'feDropShadow') {
		let color: Rgba | null;
		try {
			color = flood(only);
		} catch {
			return undefined;
		}
		if (!color) return undefined;
		return {
			kind: 'drop',
			sigma: deviation(only.getAttribute('stdDeviation') ?? '2'),
			dx: number(only.getAttribute('dx'), 2),
			dy: number(only.getAttribute('dy'), 2),
			...shadowMatrix(only),
			color,
		};
	}
	return undefined;
}

export const compose = composeAffine as unknown as (
	a: readonly number[],
	b: readonly number[],
) => readonly number[];

interface StandardTextRun {
	font: string;
	size: number;
	x: number;
	y: number;
	text: string;
	spacing: PdfTextSpacing;
	matrix: readonly number[];
}

/** How a part is painted; `other` is a paint a raster cannot sample (a pattern, a picture). */
export type PartPaint = Rgba | GradientPaint | 'other' | null | undefined;

const isPaintGradient = (paint: PartPaint): boolean =>
	!!paint && paint !== 'other' && 'shading' in paint;

export interface Collected {
	parts: SilhouettePart[];
	/** The paints of each part, in the order of `parts`. */
	paints: { fill: PartPaint; stroke: PartPaint }[];
	/** The flat paints the parts use (with their alpha). */
	colors: Rgba[];
	/** Text runs in standard PDF fonts (no outlines to blur), drawn as soft offset copies. */
	standardText: StandardTextRun[];
}

/** What reading an element's geometry needs besides the element. */
export interface CollectContext {
	fonts?: PdfFontSet | undefined;
	familyOf?: SvgFontFamilyMapper | undefined;
	/** Finds a definition by id; gradients and picture clips are `other` or unread without it. */
	resolve?: ((id: string | undefined) => Element | undefined) | undefined;
	/** Whether a picture covers its whole box; without this no unclipped picture casts a shadow. */
	opaque?: ((picture: Element) => boolean) | undefined;
	/** Reads text along a path, which is straight without it. */
	letters?: SvgLetters | undefined;
	/** Set for the shapes of a marker. */
	marking?: boolean;
	/** Leaves out what only lies on the rest: the light of a bevel (`data-bevel`). */
	bare?: boolean;
}

export const emptyCollected = (): Collected => ({
	parts: [],
	paints: [],
	colors: [],
	standardText: [],
});

class SvgTextRecorder extends PdfVectorPage {
	readonly embedded: {
		font: PdfEmbeddedFont;
		size: number;
		x: number;
		y: number;
		text: string;
		spacing: PdfTextSpacing;
		/** Where a letter on a path lies. */
		place: readonly number[];
	}[] = [];
	readonly standard: (Omit<StandardTextRun, 'matrix'> & { place: readonly number[] })[] = [];
	constructor() {
		super(1, 1);
	}
	override text(
		font: string,
		size: number,
		x: number,
		y: number,
		text: string,
		spacing: PdfTextSpacing = {},
	): void {
		const place = this.currentTransform();
		if (text.trim()) this.standard.push({ font, size, x, y, text, spacing, place });
	}
	override embeddedText(
		font: PdfCidFont,
		size: number,
		x: number,
		y: number,
		text: string,
		spacing: PdfTextSpacing = {},
	): void {
		if (font instanceof PdfEmbeddedFont && text.trim())
			this.embedded.push({
				...{ font, size, x, y, text, spacing },
				place: this.currentTransform(),
			});
	}
}

/** The id of what a pattern repeats, when it is made of copies (`svg-background-tile.ts`). */
export function repeatedId(pattern: Element): string | undefined {
	const [copy] = childElements(pattern);
	return copy?.localName === 'use' ? hrefOf(copy)?.slice(1) : undefined;
}

/** The first picture an element draws, or repeats as its fill. */
function pictureIn(element: Element, resolve: CollectContext['resolve']): Element | undefined {
	if (element.localName === 'image') return element;
	const tile = resolve?.(urlId(inherited(element, 'fill')));
	const source = tile?.localName === 'pattern' && resolve?.(repeatedId(tile));
	if (source) return pictureIn(source, undefined);
	for (const child of childElements(element)) {
		const picture = pictureIn(child, resolve);
		if (picture) return picture;
	}
	return undefined;
}

/** The shapes and text an element draws, in its own space; `false` for see-through pictures. */
export function collect(
	element: Element,
	matrix: readonly number[],
	into: Collected,
	alpha: number,
	context: CollectContext = {},
	depth = 0,
): boolean {
	const { fonts, familyOf, resolve } = context;
	const name = element.localName;
	if (
		NOT_DRAWN.has(name) ||
		element.getAttribute('display') === 'none' ||
		(context.bare && element.hasAttribute('data-bevel'))
	)
		return true;
	// A masked copy (a reflection) fades out and casts nothing of its own.
	if (depth && element.hasAttribute('mask')) return true;
	if (depth > 64) return false;
	// The root's own opacity is in the caller's `opacity` already.
	const own = depth ? alpha * number(element.getAttribute('opacity'), 1) : alpha;
	// The even colour our own drawings give for a tile, which has no pixels here.
	const even = element.getAttribute('data-even-fill');
	const picture = even ? undefined : pictureIn(element, resolve);
	const outline = (segments: PathSegment[], at = matrix) => {
		into.parts.push({ segments, fill: 'nonzero', matrix: at });
		return into.paints.push({ fill: 'other', stroke: undefined }) > 0;
	};
	if (name === 'g' && resolve && picture) {
		// A picture fill covers the outline it is clipped to.
		const clip = readClip(resolve(urlId(element.getAttribute('clip-path'))));
		if (clip?.segments.length) return outline(clip.segments, compose(matrix, clip.placed));
	}
	// What repeats a picture is as see-through as the picture.
	if (picture && name !== 'g') {
		const [x, y, width, height] = ['x', 'y', 'width', 'height'].map((side) =>
			number(element.getAttribute(side)),
		);
		return (
			!!context.opaque?.(picture) &&
			outline(parsePath(`M${x} ${y}h${width}v${height}h${-width!}Z`) ?? [])
		);
	}
	const contents = (parent: Element, start: readonly number[], more = context) =>
		childElements(parent).every((child) =>
			collect(
				child,
				parseTransform(child.getAttribute('transform')).reduce(compose, start),
				into,
				own,
				more,
				depth + 1,
			),
		);
	if (name === 'g' || name === 'svg') return contents(element, matrix);
	if (name === 'text') {
		const recorder = new SvgTextRecorder();
		const byId = resolve ?? (() => undefined);
		if (
			!context.letters?.drawSvgTextOnPath(recorder, element, own, fonts, familyOf, byId, (run) =>
				paintPdfText(recorder, run),
			)
		)
			drawSvgText(recorder, element, own, fonts, familyOf);
		const value = resolveCurrentColor(element, inherited(element, 'fill') ?? '#000000');
		const known = urlId(value) ? null : parseColor(value);
		const color = known && { ...known, a: known.a * own };
		if (color) into.colors.push(color);
		// The outlines of a font embedded whole are not read, so its text has nothing to blur.
		if (recorder.embedded.some((run) => run.font.whole)) return false;
		for (const run of recorder.embedded) {
			const segments = runOutlines(run.font, run.size, run.x, run.y, run.text, run.spacing);
			if (!segments.length) continue;
			into.parts.push(letterPart(element, segments, compose(matrix, run.place)));
			into.paints.push({ fill: color ?? 'other', stroke: undefined });
		}
		for (const run of recorder.standard)
			into.standardText.push({ ...run, matrix: compose(matrix, run.place) });
		return true;
	}
	let d: string | undefined;
	if (name === 'path') d = element.getAttribute('d') ?? '';
	else if (['rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon'].includes(name))
		d = basicShapePath(element);
	else return false;
	const segments = d === undefined ? [] : parsePath(d);
	if (!segments) throw new PdfFallback('path data');
	if (!segments.length) return true;
	const paint = (value: string | null): Rgba | GradientPaint | 'other' | null => {
		const id = urlId(value);
		if (id || value?.trim().startsWith('url(')) {
			const target = resolve?.(id);
			const gradient =
				resolve && isGradient(target) && gradientPaint(target, pathBounds(segments), resolve);
			if (!gradient) return 'other';
			const stops = gradient.shading.stops.map((stop) => ({ ...stop, a: (stop.a ?? 1) * own }));
			return { ...gradient, shading: { ...gradient.shading, stops } };
		}
		const color = parseColor(resolveCurrentColor(element, value));
		return color && { ...color, a: color.a * own };
	};
	const fill = name === 'line' ? null : paint(even ?? inherited(element, 'fill') ?? '#000000');
	const width = number(inherited(element, 'stroke-width'), 1);
	const stroke = width > 0 ? paint(inherited(element, 'stroke')) : null;
	const part: SilhouettePart = { segments, matrix, cap: lineEnds(element).cap };
	if (fill) part.fill = inherited(element, 'fill-rule') === 'evenodd' ? 'evenodd' : 'nonzero';
	if (stroke) part.stroke = width;
	if (fill || stroke) {
		into.parts.push(part);
		into.paints.push({ fill, stroke });
	}
	for (const used of [fill, stroke])
		if (used && used !== 'other' && !('shading' in used)) into.colors.push(used);
	// The shapes of a marker carry none themselves, so that it cannot hold itself.
	const markers = resolve && !context.marking ? placedMarkers(element, segments, resolve) : [];
	return markers.every(({ marker, matrix: place }) =>
		contents(marker, compose(matrix, place), { ...context, marking: true }),
	);
}

/** The silhouette of letters: hollow ones (`data-letters`) are only their outline. */
function letterPart(text: Element, segments: PathSegment[], matrix: readonly number[]) {
	const part: SilhouettePart = { segments, matrix };
	const outline =
		text.hasAttribute('data-letters') &&
		parseColor(resolveCurrentColor(text, inherited(text, 'stroke')));
	if (outline) part.stroke = number(inherited(text, 'stroke-width'), 1);
	if (!outline || number(inherited(text, 'fill-opacity'), 1) > 0) part.fill = 'nonzero';
	return part;
}

const sameColor = (a: Rgba, b: Rgba) =>
	Math.abs(a.r - b.r) + Math.abs(a.g - b.g) + Math.abs(a.b - b.b) + Math.abs(a.a - b.a) < 1e-3;

function drawStandardTextShadow(
	page: PdfVectorPage,
	runs: readonly StandardTextRun[],
	{ dx, dy, matrix: [a, b, c, d, e, f] = [1, 0, 0, 1, dx, dy] }: ShadowPlace,
	sigma: number,
	color: Rgba,
	opacity: number,
): void {
	const copies = 8;
	const offsets: [number, number][] = [[e!, f!]];
	if (sigma > 0)
		for (let index = 0; index < copies; index++) {
			const angle = (index / copies) * 2 * Math.PI;
			offsets.push([e! + Math.cos(angle) * sigma, f! + Math.sin(angle) * sigma]);
		}
	const each = 1 - Math.pow(1 - Math.min(0.999, opacity), 1 / offsets.length);
	page.op('/Span <</ActualText ()>> BDC');
	page.save();
	page.fillColor(color.r, color.g, color.b);
	page.alpha(each);
	for (const [ox, oy] of offsets) {
		for (const run of runs) {
			page.save();
			page.concat(compose([a!, b!, c!, d!, ox, oy], run.matrix));
			page.text(run.font, run.size, run.x, run.y, run.text, run.spacing);
			page.restore();
		}
	}
	page.restore();
	page.endMarked();
}

/**
 * Paints `element`'s soft shadow for `filter` in the element's own space (its transform already
 * applied). A blur of a one-colour shadow group replaces the group; a drop shadow is painted
 * beneath the element, which the caller then draws as usual.
 */
export function paintSvgShadow(
	page: PdfVectorPage,
	element: Element,
	filter: SvgShadowFilter,
	opacity: number,
	context: CollectContext = {},
): SvgShadowResult {
	const collected = emptyCollected();
	const identity = [1, 0, 0, 1, 0, 0];
	try {
		if (!collect(element, identity, collected, 1, context)) return 'none';
	} catch (error) {
		// What the shadow cannot read, the caller's own drawing reports.
		if (error instanceof PdfFallback) return 'none';
		throw error;
	}
	if (!collected.parts.length && !collected.standardText.length)
		return filter.kind === 'blur' ? 'replaced' : 'none';
	if (filter.kind === 'blur') {
		const [color] = collected.colors;
		// One silhouette holds one colour; `paintBlurredCopy` draws gradients and several colours.
		const gradient = collected.paints.some(
			({ fill, stroke }) => isPaintGradient(fill) || isPaintGradient(stroke),
		);
		if (!color || gradient || collected.colors.some((other) => !sameColor(other, color)))
			return 'none';
		const { spread } = filter;
		if (spread && collected.standardText.length) return 'none';
		if (spread) for (const part of collected.parts) part.stroke = (part.stroke ?? 0) + 2 * spread;
		if (collected.parts.length)
			drawBlurredSilhouette(page, collected.parts, filter.sigma, color, color.a * opacity);
		if (collected.standardText.length)
			drawStandardTextShadow(
				page,
				collected.standardText,
				{ dx: 0, dy: 0 },
				filter.sigma,
				color,
				color.a * opacity,
			);
		return 'replaced';
	}
	if (collected.parts.length)
		drawBlurredSilhouette(
			page,
			cast(collected.parts, filter),
			filter.sigma,
			filter.color,
			filter.color.a * opacity,
		);
	if (collected.standardText.length)
		drawStandardTextShadow(
			page,
			collected.standardText,
			filter,
			filter.sigma,
			filter.color,
			filter.color.a * opacity,
		);
	return 'under';
}
