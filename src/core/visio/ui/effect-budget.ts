import { padVisioBox, type VisioBox } from './path-box';

/**
 * What the effects of a page may cost. A browser paints a filter or a mask pixel by pixel, so its
 * time grows with the area it covers and, zoomed in, with the reach of its blur; nodes that are
 * drawn again cost what nodes cost. Measured in Chromium without a graphics card
 * (`docs/visio/parity.md`): glows and reflections that use all of it are painted in about a second at
 * 100% and two at 400%, shadows of soft edges in up to three.
 */
const MAX_AREA = 20_000;
/** What an inch of blur adds, as a share of the area. */
const BLUR = 2.5;
/** What soft edges cost beside a blur: a filter that shrinks a picture is that much slower. */
export const SOFT_EDGES = 20;
/** What any filter costs, however small, in square inches. */
const SMALLEST = 5;
const MAX_COPIED = 20_000;
/** Outlines are cut no more for the effects of a page once they have this many characters. */
export const MAX_CUTS = 1_000_000;

export const EFFECTS_OMITTED =
	'Some glows and reflections were omitted because they exceed the safe drawing limit.';

export const SOFTNESS_OMITTED =
	'Some shadows of shapes with soft edges are drawn sharp because they exceed the safe drawing limit.';

export interface EffectBudget {
	/** Width and height of the page in inches. */
	page: readonly [width: number, height: number];
	warnings: Set<string>;
	/** Shapes and paths drawn, and what was drawn again for a glow, a reflection or a shadow. */
	nodes: number;
	/** What is left of the limit that the paths of solids have of their own. */
	solids?: { paths: number };
	copied: number;
	castCost: number;
	/** Square inches that filters and masks paint, weighted by their blur. */
	area: number;
	/** The same of shadows, which are never left out. */
	shade: number;
	/** Characters of the outlines that end where a reflection does. */
	cut: number;
}
/** Everything painted so far, copies included, to tell what was added since. */
export const spentSoFar = ({ nodes, solids, copied, castCost, area, shade }: EffectBudget) => ({
	nodes: nodes - (solids?.paths ?? 0) + copied + castCost,
	area: area + shade,
});
export type Spent = ReturnType<typeof spentSoFar>;
/** What it costs to show all painted since `before` once more, filters included, under one of `area`. */
export function spentAgain(budget: EffectBudget, before: Spent, area: number): Spent {
	const now = spentSoFar(budget);
	return { nodes: now.nodes - before.nodes, area: now.area - before.area + area };
}

/** What a filter over a box of the page costs; what lies beside the page is not painted. */
export function effectArea(
	{ page: [width, height] }: EffectBudget,
	box: VisioBox,
	blur: number,
	weight = 1,
): number {
	const [left, bottom, right, top] = padVisioBox(box, blur);
	const across = Math.min(right, width) - Math.max(left, 0),
		up = Math.min(top, height) - Math.max(bottom, 0);
	return SMALLEST + Math.max(0, across) * Math.max(0, up) * (1 + BLUR * blur) * weight;
}

/** How many more nodes a page has room to draw again. */
export const roomForCopies = ({ copied }: EffectBudget): number => MAX_COPIED - copied;

/**
 * Counts an effect. False, with a note, once that is too much for the page. Shadows take their share
 * first, wherever they lie, but never more than half.
 */
export function admitEffect(
	budget: EffectBudget,
	{ nodes = 0, area = 0 }: Partial<Spent>,
	omitted = EFFECTS_OMITTED,
): boolean {
	if (
		nodes > roomForCopies(budget) ||
		budget.area + area > MAX_AREA - Math.min(budget.shade, MAX_AREA / 2)
	) {
		budget.warnings.add(omitted);
		return false;
	}
	budget.copied += nodes;
	budget.area += area;
	return true;
}
