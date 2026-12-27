import { visioRenderedGradientStopCount } from './native-gradient-stops';
import type { VisioFillGradient, VisioPage, VisioPatternUse } from './model';

/** What all custom patterns of a drawing may take, well inside the limits of a scene. */
export const PATTERN_BUDGET: VisioPatternUse = {
	work: 2_000_000,
	paints: 5000,
	stops: 60_000,
	characters: 8_000_000,
};
/** What a drawing may hold in all; the scene is refused beyond it (`assertViewableDocument`). */
const SCENE = { shapes: 25_000, geometry: 100_000, characters: 16_000_000, stops: 100_000 };

/** The most one shape may take: more would be slow to draw. `work` also counts samples of its lines. */
export const SHAPE_BUDGET: VisioPatternUse & { nodes: number } = {
	nodes: 60_000,
	work: 150_000,
	paints: 2500,
	stops: 20_000,
	characters: 2_000_000,
};
export const LIMITS = ['work', 'paints', 'stops', 'characters'] as const;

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
	const stack = pages.flatMap((page) => page.shapes);
	while (stack.length) {
		const shape = stack.pop()!;
		shapes++;
		geometry += shape.geometry.length;
		for (const { path } of shape.geometry) characters += path.length;
		stops += paintedStops(shape.style.fillGradient) + paintedStops(shape.style.lineGradient);
		for (const child of shape.children) stack.push(child);
	}
	return (
		shapes <= Math.min(maxShapes, SCENE.shapes) &&
		geometry <= SCENE.geometry &&
		characters <= SCENE.characters &&
		stops <= SCENE.stops
	);
}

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
		patternsFitScene(pages, maxShapes)
	);
}
