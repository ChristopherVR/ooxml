import { damaged } from './source-model';

/** Steps left for cutting concave polygons, shared by a whole model so the work stays linear. */
export interface PolygonBudget {
	steps: number;
}

export const polygonBudget = (): PolygonBudget => ({ steps: 20_000_000 });

/**
 * Splits a polygon into triangles, given as positions in `polygon`. A convex polygon is cut as a
 * fan; a concave one by removing ears in the plane of its area vector. Returns false when the
 * budget ran out and the rest was cut as a fan.
 */
export function triangulate(
	polygon: readonly number[],
	positions: Float64Array,
	budget: PolygonBudget,
	emit: (a: number, b: number, c: number) => void,
): boolean {
	const count = polygon.length;
	if (count < 3) damaged('A face has fewer than three corners.');
	if (count === 3) {
		emit(0, 1, 2);
		return true;
	}
	const flat = project(polygon, positions);
	const isConvex = (a: number, b: number, c: number) => turn(flat, a, b, c) >= 0;
	const ring = Array.from({ length: count }, (_, i) => i);
	let concave = ring.filter((i) => !isConvex((i + count - 1) % count, i, (i + 1) % count));
	let complete = true;
	if (concave.length) {
		let at = 0;
		let missed = 0;
		while (ring.length > 3 && missed < ring.length) {
			budget.steps -= concave.length + 1;
			if (budget.steps < 0) {
				complete = false;
				break;
			}
			const size = ring.length;
			const a = ring[(at + size - 1) % size]!;
			const b = ring[at % size]!;
			const c = ring[(at + 1) % size]!;
			const ear = turn(flat, a, b, c) > 0 && !concave.some((p) => inside(flat, p, a, b, c));
			if (ear) {
				emit(a, b, c);
				budget.steps -= size;
				ring.splice(at % size, 1);
				if (concave.includes(b)) concave = concave.filter((p) => p !== b);
				at %= ring.length;
				missed = 0;
			} else {
				at = (at + 1) % size;
				missed++;
			}
		}
	}
	// What is left is a convex polygon, one triangle, or a polygon that crosses itself.
	for (let i = 1; i + 1 < ring.length; i++) emit(ring[0]!, ring[i]!, ring[i + 1]!);
	return complete;
}

/** The corners in 2D, seen from the side they wind anticlockwise on. */
function project(polygon: readonly number[], positions: Float64Array): Float64Array {
	const count = polygon.length;
	const at = (corner: number, axis: number) => positions[polygon[corner]! * 3 + axis]!;
	let nx = 0;
	let ny = 0;
	let nz = 0;
	for (let i = 0; i < count; i++) {
		const next = (i + 1) % count;
		const [ax, ay, az] = [at(i, 0) - at(0, 0), at(i, 1) - at(0, 1), at(i, 2) - at(0, 2)];
		const [bx, by, bz] = [at(next, 0) - at(0, 0), at(next, 1) - at(0, 1), at(next, 2) - at(0, 2)];
		nx += ay * bz - az * by;
		ny += az * bx - ax * bz;
		nz += ax * by - ay * bx;
	}
	const [x, y, z] = [Math.abs(nx), Math.abs(ny), Math.abs(nz)];
	const [u, v, sign] = x >= y && x >= z ? [1, 2, nx] : y >= z ? [2, 0, ny] : [0, 1, nz];
	const flat = new Float64Array(count * 2);
	for (let i = 0; i < count; i++) {
		flat[i * 2] = at(i, u) - at(0, u);
		flat[i * 2 + 1] = (at(i, v) - at(0, v)) * (sign < 0 ? -1 : 1);
	}
	return flat;
}

/** Twice the signed area of a triangle: positive for a left turn. */
function turn(flat: Float64Array, a: number, b: number, c: number): number {
	const x = flat[a * 2]!;
	const y = flat[a * 2 + 1]!;
	return (flat[b * 2]! - x) * (flat[c * 2 + 1]! - y) - (flat[b * 2 + 1]! - y) * (flat[c * 2]! - x);
}

/** Whether `p` is in the triangle or on its edge; a corner of it, or a point on one, is not. */
function inside(flat: Float64Array, p: number, a: number, b: number, c: number): boolean {
	const onCorner = (q: number) =>
		flat[p * 2] === flat[q * 2] && flat[p * 2 + 1] === flat[q * 2 + 1];
	if (onCorner(a) || onCorner(b) || onCorner(c)) return false;
	return turn(flat, a, b, p) >= 0 && turn(flat, b, c, p) >= 0 && turn(flat, c, a, p) >= 0;
}
