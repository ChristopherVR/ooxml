/**
 * Affine / piecewise-affine fallback for a WordArt envelope glyph whose
 * outline is not obtainable (no font file and no DOM canvas to trace the
 * browser's own rendering with, e.g. server-side rendering or a test
 * environment). With an outline available, `text-warp-glyph-outline.ts`
 * warps it exactly instead and none of this runs.
 *
 * The glyph renders as an SVG `<text>` at its unwarped layout position, with
 * a full `matrix(a b c d e f)` least-squares fit of the envelope mapping
 * (`envelope-map.ts`) over its ink box. When one affine misses the
 * mapping by more than {@link SLICE_TOLERANCE_FRACTION} of the shape box
 * height anywhere inside the glyph box
 * (a wide glyph on a strongly curved envelope), the glyph is split into up
 * to {@link MAX_ENVELOPE_GLYPH_SLICES} vertical bands, each clipped to its
 * own x-range (in the same pre-transform layout space `x`/`y` are in) and
 * carrying its own fit, so the pieces tile the glyph.
 */
import type { AffineMatrix } from '../../geometry/affine';
import type { EnvelopeWarp } from './envelope-map';

/** Never split a single glyph into more than this many rendered pieces. */
export const MAX_ENVELOPE_GLYPH_SLICES = 24;

/**
 * Largest acceptable miss between a piece's affine and the true mapping, as
 * a fraction of the shape box height (never below half a pixel).
 */
const SLICE_TOLERANCE_FRACTION = 0.005;
const MIN_SLICE_TOLERANCE_PX = 0.5;

/** Grid resolution (per axis) the affine fit and its error are measured on. */
const FIT_GRID = 5;

/** How far past a glyph's outer ink edge its outermost clip rects reach. */
const CLIP_OVERHANG = 100000;

/** One rendered piece of a glyph: clipped to its own x-band, its own affine fit. */
export interface EnvelopeGlyphSlice {
	/** Left edge of this slice's clip rect, in the glyph's own (pre-transform) x. */
	clipX0: number;
	/** Right edge of this slice's clip rect, in the glyph's own (pre-transform) x. */
	clipX1: number;
	/** SVG `matrix(a b c d e f)` fit of the envelope mapping over this slice. */
	transform: string;
}

/** The rectangle (layout units) an affine fit covers. */
export interface GlyphFitBox {
	x0: number;
	x1: number;
	y0: number;
	y1: number;
}

interface FitResult {
	affine: AffineMatrix;
	error: number;
}

/** A centred rectangular grid has zero cross terms (sum x, sum y, sum xy).
 * Solve the two slopes independently, avoiding cancellation for narrow slices
 * near the end of a long line. The intercept is the mean mapped point. */
function fitAffine(warp: EnvelopeWarp, box: GlyphFitBox): FitResult {
	const cx = (box.x0 + box.x1) / 2,
		cy = (box.y0 + box.y1) / 2;
	const samples: { x: number; y: number; u: number; v: number }[] = [];
	let xx = 0,
		yy = 0,
		xu = 0,
		xv = 0,
		yu = 0,
		yv = 0,
		sumU = 0,
		sumV = 0;
	for (let i = 0; i < FIT_GRID; i++) {
		const x = (box.x1 - box.x0) * (i / (FIT_GRID - 1) - 0.5);
		for (let j = 0; j < FIT_GRID; j++) {
			const y = (box.y1 - box.y0) * (j / (FIT_GRID - 1) - 0.5);
			const { x: u, y: v } = warp.map(cx + x, cy + y);
			samples.push({ x, y, u, v });
			xx += x * x;
			yy += y * y;
			xu += x * u;
			xv += x * v;
			yu += y * u;
			yv += y * v;
			sumU += u;
			sumV += v;
		}
	}
	const a = xx ? xu / xx : 1,
		b = xx ? xv / xx : 0,
		c = yy ? yu / yy : 0,
		d = yy ? yv / yy : 1;
	const u0 = sumU / samples.length,
		v0 = sumV / samples.length;
	let error = 0;
	for (const { x, y, u, v } of samples)
		error = Math.max(error, Math.hypot(a * x + c * y + u0 - u, b * x + d * y + v0 - v));
	return { affine: [a, b, c, d, u0 - a * cx - c * cy, v0 - b * cx - d * cy], error };
}

function formatMatrix(m: AffineMatrix): string {
	return `matrix(${m.map((v) => (Number.isFinite(v) ? v : 0)).join(' ')})`;
}

/** A glyph's single-affine transform plus, when one affine is not enough, its slices. */
export interface GlyphAffineFit {
	transform: string;
	slices?: EnvelopeGlyphSlice[];
}

/**
 * Fit the envelope mapping over a glyph's ink `box`, slicing it into
 * vertical bands when a single affine misses by more than the tolerance.
 */
export function fitGlyphEnvelopeAffine(
	warp: EnvelopeWarp,
	box: GlyphFitBox,
	shapeHeight = 0,
): GlyphAffineFit {
	const tolerance = Math.max(MIN_SLICE_TOLERANCE_PX, shapeHeight * SLICE_TOLERANCE_FRACTION);
	const whole = fitAffine(warp, box);
	const transform = formatMatrix(whole.affine);
	if (whole.error <= tolerance || !(box.x1 > box.x0)) {
		return { transform };
	}
	let pieces: FitResult[] = [];
	let count = 2;
	for (; count <= MAX_ENVELOPE_GLYPH_SLICES; count++) {
		const step = (box.x1 - box.x0) / count;
		pieces = Array.from({ length: count }, (_, i) =>
			fitAffine(warp, { ...box, x0: box.x0 + step * i, x1: box.x0 + step * (i + 1) }),
		);
		if (pieces.every((p) => p.error <= tolerance)) {
			break;
		}
	}
	const n = pieces.length;
	const step = (box.x1 - box.x0) / n;
	return {
		transform,
		slices: pieces.map((p, i) => ({
			clipX0: i === 0 ? box.x0 - CLIP_OVERHANG : box.x0 + step * i,
			clipX1: i === n - 1 ? box.x1 + CLIP_OVERHANG : box.x0 + step * (i + 1),
			transform: formatMatrix(p.affine),
		})),
	};
}
