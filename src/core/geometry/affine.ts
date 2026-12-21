/** SVG-compatible affine coefficients, shared by geometry and bounded vector scenes. */
export type AffineMatrix = readonly [number, number, number, number, number, number];
export const IDENTITY_AFFINE: AffineMatrix = Object.freeze([1, 0, 0, 1, 0, 0] as const);
export function composeAffine(a: AffineMatrix, b: AffineMatrix): AffineMatrix {
	return [
		a[0] * b[0] + a[2] * b[1],
		a[1] * b[0] + a[3] * b[1],
		a[0] * b[2] + a[2] * b[3],
		a[1] * b[2] + a[3] * b[3],
		a[0] * b[4] + a[2] * b[5] + a[4],
		a[1] * b[4] + a[3] * b[5] + a[5],
	];
}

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
