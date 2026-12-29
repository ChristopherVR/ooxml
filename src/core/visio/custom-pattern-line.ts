import type { VisioPatternPaint } from './model';
import { PatternLimit, spend, type PatternBudget } from './custom-pattern-budget';
import { firstAbove, type Placement } from './custom-pattern-outline';
import { patternPaints, type PatternInks } from './custom-pattern-paint';
import { lineRows, lineStrips, type Strip } from './custom-pattern-path';
import type { PatternSource } from './custom-pattern-source';

/** How a line pattern follows the line: the PatternFlags of its master. */
const MODE = 48;
const TILE = 16;
const STRETCH = 32;
export const ANNOTATE = 48;
export const SCALED_LINE = 64;

/** How many repeats fit a stretch: the nearest whole number, half rounded up, and at least one. */
const repeats = (length: number, tile: number) =>
	Math.max(1, Math.floor(length / tile + 0.5 + 1e-6));

/**
 * A line pattern along a line, measured in Visio 16 (`scripts/office/visio/record-visio-patterns.ps1`):
 *
 * - The region is as high as the line is wide, or keeps its own size at the page's scale (`scale`).
 * - Deformed (0): each repeat is stretched to a whole number per stretch and bent along the line.
 *   Both sides of a corner stop where the inner edges meet.
 * - Tiled (16) and annotated (48): repeats keep their shape, centred on equal shares of the whole line,
 *   corners included, and turned with it. An annotated line is drawn below them.
 * - Stretched (32): one repeat covers the line, mitred at its corners.
 *
 * Where the line has a gap the pattern goes on straight across it.
 */
export function linePatternPaints(
	source: PatternSource,
	path: string,
	scale: number,
	inks: PatternInks,
	budget: PatternBudget,
): VisioPatternPaint[] {
	const mode = source.flags & MODE;
	const { width, half } = source;
	const rigid = mode === TILE || mode === ANNOTATE;
	// Visio paints nothing for a picture that would have to be bent or stretched.
	if (!(scale > 0) || (source.picture && !rigid)) return [];
	const places: Placement[] = [];
	let overlapping = false;
	const corners = mode === STRETCH ? 'join' : mode === 0 ? 'trim' : 'pass';
	for (const strip of lineStrips(lineRows(path, budget), half * scale, corners)) {
		const count = mode === STRETCH ? 1 : repeats(strip.length, width * scale);
		const room = Math.min(budget.nodes, budget.work);
		if (!((places.length + count) * Math.max(1, source.nodes) <= room)) throw new PatternLimit();
		// Paid before they are made: a later stretch may still be too much for the shape.
		spend(budget, 'work', count);
		const step = strip.length / count;
		if (rigid && step < width * scale * 0.999) overlapping = true;
		for (let i = 0; i < count; i++)
			places.push(
				rigid
					? tile(strip, (i + 0.5) * step, scale, source)
					: stretched(strip, i * step, step, scale, source),
			);
	}
	return patternPaints(source, places, inks, budget, overlapping);
}

/** A repeat in its own shape, centred on the line at a distance along it. */
function tile(strip: Strip, s: number, scale: number, { width, half }: PatternSource): Placement {
	// In a corner the row after it counts.
	const [x, y] = strip.at(s + 1e-7, 0);
	const [nx, ny] = strip.at(s + 1e-7, 1);
	const length = Math.hypot(nx - x, ny - y) || 1;
	// The unit vector to the left of the line, and the one along it.
	const [lx, ly] = [(nx - x) / length, (ny - y) / length];
	const [ax, ay] = [ly, -lx];
	return affine(
		[ax * scale, ay * scale],
		[lx * scale, ly * scale],
		[x - ((ax * width) / 2 + lx * half) * scale, y - ((ay * width) / 2 + ly * half) * scale],
	);
}

/** A repeat that fills the line from `from` over `step`. */
function stretched(
	strip: Strip,
	from: number,
	step: number,
	scale: number,
	{ width, half }: PatternSource,
): Placement {
	if (!strip.straight) {
		const { joints } = strip;
		// Only its own: a long line has many repeats and many joints.
		const own = joints.slice(firstAbove(joints, from), firstAbove(joints, from + step));
		return {
			at: ([x, y]) => strip.at(from + (x / width) * step, (y - half) * scale),
			breaks: own.map((s) => ((s - from) / step) * width),
		};
	}
	// One direction for the whole stretch, so that its repeats are the same but for a shift.
	const [x0, y0] = strip.at(0, 0);
	const [ax, ay] = strip.at(1, 0);
	const along = step / width;
	const [lx, ly] = [y0 - ay, ax - x0];
	const [x, y] = strip.at(from, -half * scale);
	return affine([(ax - x0) * along, (ay - y0) * along], [lx * scale, ly * scale], [x, y]);
}

const round = (value: number) => Math.round(value * 1e12) / 1e12;
const affine = (
	x: readonly [number, number],
	y: readonly [number, number],
	at: readonly [number, number],
): Placement => ({
	matrix: [round(x[0]), round(x[1]), round(y[0]), round(y[1]), at[0], at[1]],
});
