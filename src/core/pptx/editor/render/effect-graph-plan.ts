/**
 * What it takes to paint an effect graph (`EffectPaintGraph`) as one SVG filter: its steps with
 * every number checked, the region they reach, and whether that is little enough work. The loader
 * asks before it offers a graph, and the renderer asks again for the element's present size and
 * for a graph that came from a co-author.
 *
 * Work is counted per megapixel of the filter region in milliseconds, as measured in Chromium
 * (software raster, region filled): blurs and erosions dominate, and everything else is cheap once.
 * Chromium may paint an image again for every step that reads it, so a step costs all that leads to
 * it each time: three glows of glows took five seconds, where three glows side by side took none.
 *
 * @module render/effect-graph-plan
 */
import type { EffectPaintGraph } from '../../core/types/effect-dag';

/** A step with its numbers checked; `dx` and `dy` are in the element's own axes. */
export type PlannedEffectStep =
	| { kind: 'source' }
	| { kind: 'matrix'; input: number; values: number[] }
	| { kind: 'offset'; input: number; dx: number; dy: number }
	| { kind: 'blur'; input: number; deviation: number }
	| { kind: 'grow'; input: number; radius: number }
	| { kind: 'mask'; input: number; mask: number }
	| { kind: 'composite'; layers: readonly { image: number; blend?: string }[] };

export interface EffectGraphPlan {
	steps: PlannedEffectStep[];
	output: number;
	/** The filter region in pixels, from the corner of the element. */
	region: { x: number; y: number; width: number; height: number };
}

const MAX_STEPS = 200;
/** Images read by all steps together. Chromium crashes on a long enough chain of blends. */
const MAX_READS = 200;
/** Blurs, grown and shrunk silhouettes of one graph. */
const MAX_SOFT_STEPS = 8;
/** Milliseconds one element may take. */
const MAX_COST = 150;
/** How far the picture can reach past the element, in pixels: about the width of a slide. */
const MAX_REACH = 1280;
/** Room for outlines and for text and group members that lie outside the element. */
const OWN_REACH = 100;
/** Offset copies that grow a silhouette (`grownSilhouetteMarkup`), and the silhouette itself. */
const GROW_COPIES = 37;
const PRIMITIVE_COST = 0.35;
const BLEND_COST = 2;
const blurCost = (deviation: number) => Math.min(70, 0.7 * deviation);
const erodeCost = (radius: number) => Math.min(6 * radius, 3 * radius + 30);

const within = (value: unknown, limit: number): number =>
	typeof value === 'number' && Number.isFinite(value)
		? Math.min(limit, Math.max(-limit, value))
		: 0;

/** The plan, or `undefined` for a graph that is malformed or too much to paint. */
export function planEffectGraph(
	graph: EffectPaintGraph,
	box: { width: number; height: number; rotation?: number | undefined },
): EffectGraphPlan | undefined {
	const { steps, output } = graph;
	if (!Number.isFinite(box.width) || !Number.isFinite(box.height)) return undefined;
	if (!Array.isArray(steps) || steps.length > MAX_STEPS) return undefined;
	const planned: PlannedEffectStep[] = [];
	const costs: number[] = [];
	/** How far each image reaches past the left, top, right and bottom of the element. */
	const reaches: number[][] = [];
	let soft = 0;
	let reads = 0;
	for (const [index, step] of steps.entries()) {
		if (index === 0) {
			if (step?.kind !== 'source') return undefined;
			planned.push({ kind: 'source' });
			costs.push(0.1);
			reaches.push([OWN_REACH, OWN_REACH, OWN_REACH, OWN_REACH]);
			continue;
		}
		const next = planStep(step, box);
		if (!next || next.kind === 'source') return undefined;
		const inputs =
			next.kind === 'composite'
				? next.layers.map(({ image }) => image)
				: next.kind === 'mask'
					? [next.input, next.mask]
					: [next.input];
		const known = (input: number) => Number.isInteger(input) && input >= 0 && input < index;
		reads += inputs.length;
		if (inputs.length === 0 || reads > MAX_READS || !inputs.every(known)) return undefined;
		let cost = inputs.reduce((sum, input) => sum + PRIMITIVE_COST + (costs[input] ?? 0), 0);
		let spread = 0;
		if (next.kind === 'blur') {
			spread = 3 * next.deviation;
			cost += blurCost(next.deviation);
		} else if (next.kind === 'grow') {
			spread = Math.max(0, next.radius);
			if (next.radius > 0) cost *= GROW_COPIES;
			else cost += erodeCost(-next.radius);
		}
		if (next.kind === 'composite') {
			cost += BLEND_COST * next.layers.filter(({ blend }) => blend && blend !== 'over').length;
		}
		if (next.kind === 'blur' || next.kind === 'grow') soft += 1;
		const [dx, dy] = next.kind === 'offset' ? [next.dx, next.dy] : [0, 0];
		const reach = [-dx, -dy, dx, dy].map((move, side) =>
			Math.min(
				MAX_REACH,
				move + spread + Math.max(...inputs.map((input) => reaches[input]?.[side] ?? 0)),
			),
		);
		if (soft > MAX_SOFT_STEPS) return undefined;
		planned.push(next);
		costs.push(cost);
		reaches.push(reach);
	}
	if (!Number.isInteger(output) || !planned[output]) return undefined;
	const [left = 0, top = 0, right = 0, bottom = 0] = [0, 1, 2, 3].map((side) =>
		Math.ceil(Math.max(...reaches.map((reach) => reach[side] ?? 0))),
	);
	const width = Math.max(1, box.width) + left + right;
	const height = Math.max(1, box.height) + top + bottom;
	return (costs[output] ?? 0) * ((width * height) / 1e6) <= MAX_COST
		? { steps: planned, output, region: { x: -left, y: -top, width, height } }
		: undefined;
}

/** One step with its numbers in range; `undefined` when it is not a step. Inputs are not checked. */
function planStep(
	step: EffectPaintGraph['steps'][number] | undefined,
	box: { width: number; height: number; rotation?: number | undefined },
): PlannedEffectStep | undefined {
	switch (step?.kind) {
		case 'matrix':
			return Array.isArray(step.values) && step.values.length === 20
				? { kind: 'matrix', input: step.input, values: step.values.map((v) => within(v, 1e4)) }
				: undefined;
		case 'offset': {
			const turn = step.onSlide ? (within(box.rotation, 3600) * Math.PI) / 180 : 0;
			const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
			const x = within(step.x, MAX_REACH) + within(step.relativeX, 100) * box.width;
			const y = within(step.y, MAX_REACH) + within(step.relativeY, 100) * box.height;
			return {
				kind: 'offset',
				input: step.input,
				dx: within(x * cos + y * sin, MAX_REACH),
				dy: within(y * cos - x * sin, MAX_REACH),
			};
		}
		case 'blur':
			return {
				kind: 'blur',
				input: step.input,
				deviation: Math.max(0, within(step.deviation, MAX_REACH / 3)),
			};
		case 'grow':
			return { kind: 'grow', input: step.input, radius: within(step.radius, MAX_REACH) };
		case 'mask':
			return { kind: 'mask', input: step.input, mask: step.mask };
		case 'composite':
			return Array.isArray(step.layers) && step.layers.every(Boolean)
				? { kind: 'composite', layers: step.layers }
				: undefined;
		default:
			return undefined;
	}
}
