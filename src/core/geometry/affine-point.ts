// Not in the geometry entry: every document format loads that chunk, and only the PDF effects and the
// 3-D shapes of a sheet need these.
import type { AffineMatrix } from './affine';

/** A point (x, y) through `[a, b, c, d, e, f]`. */
export function transformAffinePoint(
	m: readonly number[],
	x: number,
	y: number,
): { x: number; y: number } {
	return { x: m[0]! * x + m[2]! * y + m[4]!, y: m[1]! * x + m[3]! * y + m[5]! };
}

/** The inverse of an affine map, or `undefined` when it flattens the plane. */
export function invertAffine(m: readonly number[]): AffineMatrix | undefined {
	const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] = m;
	const det = a * d - b * c;
	if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return undefined;
	return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
}
