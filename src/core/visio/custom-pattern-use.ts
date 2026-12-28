import { VisioGradientStopCounter, visioRenderedGradientStopCount } from './native-gradient-stops';
import { isDrawnMetafile } from './metafile-drawing';
import type { VisioFillGradient, VisioPage, VisioPatternUse, VisioShape } from './model';
import { visioPatternShapes } from './pattern-shapes';
import { VISIO_MAX_GEOMETRY, VISIO_MAX_SHAPES } from './scene-limits';

export const LIMITS = ['work', 'paints', 'stops', 'characters'] as const;
type PatternTotals = Pick<VisioPatternUse, (typeof LIMITS)[number]>;

/** What all custom patterns of a drawing may take, well inside the limits of a scene. */
export const PATTERN_BUDGET: PatternTotals = {
	work: 2_000_000,
	paints: 5000,
	stops: 60_000,
	characters: 8_000_000,
};
/** What a drawing may hold in all; the scene is refused beyond it (`assertViewableDocument`). */
const SCENE = {
	shapes: VISIO_MAX_SHAPES,
	geometry: VISIO_MAX_GEOMETRY,
	characters: 16_000_000,
	stops: 100_000,
	pixels: 64_000_000,
	drawnPixels: 256_000_000,
	pictureBytes: 64 * 1024 * 1024,
};

/** The most one shape may take: more would be slow to draw. `work` also counts samples of its lines. */
export const SHAPE_BUDGET: PatternTotals & { nodes: number } = {
	nodes: 60_000,
	work: 150_000,
	paints: 2500,
	stops: 20_000,
	characters: 2_000_000,
};

/** What an SVG export allows a page, less what is not counted here. */
export const EXPORT_BYTES = 14.5 * 1024 * 1024;

/** A gradient's stops as they are painted, in each of its parts. */
export const paintedStops = (gradient: VisioFillGradient | undefined): number =>
	gradient
		? visioRenderedGradientStopCount(gradient) *
			(gradient.type === 'regions' ? gradient.regions.length : 1)
		: 0;

const usedBy = (pages: readonly VisioPage[], key: (typeof LIMITS)[number]) =>
	pages.reduce((sum, { patternUse }) => sum + (patternUse?.[key] ?? 0), 0);

/** Whether pages with custom patterns stay within what a scene may hold. */
export function patternsFitScene(
	pages: readonly VisioPage[],
	maxShapes: number = SCENE.shapes,
): boolean {
	if (!pages.some(({ patternUse }) => patternUse)) return true;
	let shapes = usedBy(pages, 'paints'),
		geometry = shapes,
		characters = usedBy(pages, 'characters'),
		stops = usedBy(pages, 'stops');
	let pixels = 0,
		drawnPixels = 0,
		pictureBytes = 0,
		pictured = false;
	const pictures = new Set<Uint8Array>();
	const addPicture = ({ image }: VisioShape) => {
		if (!image) return;
		const own = isDrawnMetafile(image) ? 0 : image.pixelWidth * image.pixelHeight;
		drawnPixels += own;
		if (pictures.has(image.bytes)) return;
		pictures.add(image.bytes);
		pixels += own;
		pictureBytes += image.bytes.byteLength;
	};
	const counter = new VisioGradientStopCounter();
	const stack = pages.flatMap((page) => page.shapes);
	while (stack.length) {
		const shape = stack.pop()!;
		shapes++;
		geometry += shape.geometry.length;
		addPicture(shape);
		for (const paint of visioPatternShapes(shape))
			if (paint.image) {
				pictured = true;
				addPicture(paint);
			}
		for (const { path } of shape.geometry) characters += path.length;
		for (const gradient of [shape.style.fillGradient, shape.style.lineGradient])
			if (gradient)
				stops += counter.add(gradient, gradient.type === 'regions' ? gradient.regions.length : 1);
		for (const child of shape.children) stack.push(child);
	}
	return (
		shapes <= Math.min(maxShapes, SCENE.shapes) &&
		geometry <= SCENE.geometry &&
		characters <= SCENE.characters &&
		stops <= SCENE.stops &&
		(!pictured ||
			(pixels <= SCENE.pixels &&
				drawnPixels <= SCENE.drawnPixels &&
				pictureBytes <= SCENE.pictureBytes))
	);
}

/** The SVG sizes of each page together with the backgrounds drawn behind it; NaN where not known. */
export function patternOutputs(
	pages: readonly VisioPage[],
): Map<VisioPage, { plain: number; output: number }> {
	const byId = new Map(pages.map((page) => [page.id, page]));
	const sums: ReturnType<typeof patternOutputs> = new Map();
	for (const page of pages) {
		const chain: VisioPage[] = [];
		let at: VisioPage | undefined = page;
		for (; at && !sums.has(at); at = byId.get(at.backgroundPageId ?? '')) {
			// Backgrounds that go round in a circle end here.
			sums.set(at, { plain: 0, output: 0 });
			chain.push(at);
		}
		let { plain, output } = (at && sums.get(at)) ?? { plain: 0, output: 0 };
		while (chain.length) {
			const here = chain.pop()!;
			const use = here.patternUse;
			plain += use?.plain ?? NaN;
			output += use?.output ?? 0;
			sums.set(here, { plain, output });
		}
	}
	return sums;
}
/** A page too large to export without any pattern loses nothing by them. */
export const fitsExport = ({ plain, output }: { plain: number; output: number }): boolean =>
	!output || plain > EXPORT_BYTES || plain + output <= EXPORT_BYTES;

/**
 * Whether pages that were read apart hold the custom patterns that one read of the drawing would give
 * them. That read must have room for every pattern drawn, and, for a pattern left out, as much as the
 * page alone had when it gave up.
 */
export function patternsMerge(pages: readonly VisioPage[], maxShapes?: number): boolean {
	const omitted = new Set(pages.map(({ patternUse }) => patternUse?.omitted));
	return (
		!omitted.has('drawing') &&
		LIMITS.every(
			(key) =>
				usedBy(pages, key) <= PATTERN_BUDGET[key] - (omitted.has('page') ? SHAPE_BUDGET[key] : 0),
		) &&
		patternsFitScene(pages, maxShapes) &&
		[...patternOutputs(pages).values()].every(fitsExport)
	);
}
