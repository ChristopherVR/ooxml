/**
 * Paints a mesh shading into pixels. Colour values are carried across each triangle and turned into
 * colours pixel by pixel, so a function or a CMYK colour space gives what it says between the
 * corners too. Patches are divided into cells of a few pixels, painted so that where a patch folds
 * over itself the larger v, then the larger u, lies on top (ISO 32000-1 section 8.7.4.5.7).
 */
import { apply, type Matrix } from './matrix';
import type { Mesh, PatchMesh } from './mesh-read';

export interface MeshRaster {
	width: number;
	height: number;
	rgb: Uint8Array;
	/** 255 where the mesh paints. */
	alpha: Uint8Array;
}

/** Writes the colour of `values` (as `count` numbers) into `out` at `at`. */
export type MeshColor = (values: readonly number[], out: Uint8Array, at: number) => void;

/** The side of a patch's cells, pixels, and how many it is divided into at most each way. */
const CELL = 6;
const MAX_CELLS = 64;
/** Work of one painted pixel, of one row of a triangle, and of one triangle, in the image budget. */
const PIXEL = 6;
const TRIANGLE = 24;

class Painter {
	/** Colour values at the start of a row, per pixel, and of the pixel being painted. */
	readonly #values: number[];

	constructor(
		readonly raster: MeshRaster,
		readonly count: number,
		readonly color: MeshColor,
		readonly budget: { left: number },
	) {
		this.#values = Array.from<number>({ length: count }).fill(0);
	}

	/** Paints one triangle; `points` holds x and y, `colors` `count` values, for each corner number. */
	triangle(points: ArrayLike<number>, colors: ArrayLike<number>, a: number, b: number, c: number) {
		this.budget.left -= TRIANGLE;
		const { width, height, rgb, alpha } = this.raster;
		const [ax, ay] = [points[a * 2]!, points[a * 2 + 1]!];
		const [bx, by] = [points[b * 2]!, points[b * 2 + 1]!];
		const [cx, cy] = [points[c * 2]!, points[c * 2 + 1]!];
		const area = (bx - ax) * (cy - ay) - (cx - ax) * (by - ay);
		if (!area || !Number.isFinite(area)) return;
		// Rows and pixels whose centres lie inside, edges included so that neighbours leave no gap.
		const top = Math.max(0, Math.ceil(Math.min(ay, by, cy) - 0.5));
		const bottom = Math.min(height - 1, Math.floor(Math.max(ay, by, cy) - 0.5));
		for (let row = top; row <= bottom; row++) {
			const y = row + 0.5;
			let from = Infinity;
			let to = -Infinity;
			const cross = (px: number, py: number, qx: number, qy: number) => {
				if ((py < y && qy < y) || (py > y && qy > y)) return;
				if (py === qy) {
					from = Math.min(from, px, qx);
					to = Math.max(to, px, qx);
					return;
				}
				const x = px + ((y - py) * (qx - px)) / (qy - py);
				from = Math.min(from, x);
				to = Math.max(to, x);
			};
			cross(ax, ay, bx, by);
			cross(bx, by, cx, cy);
			cross(cx, cy, ax, ay);
			const first = Math.max(0, Math.ceil(from - 0.5 - 1e-6));
			const last = Math.min(width - 1, Math.floor(to - 0.5 + 1e-6));
			this.budget.left -= PIXEL * Math.max(1, last - first + 1);
			if (this.budget.left < 0) return;
			for (let column = first; column <= last; column++) {
				const x = column + 0.5;
				const wb = Math.min(1, Math.max(0, ((x - ax) * (cy - ay) - (cx - ax) * (y - ay)) / area));
				const wc = Math.min(1, Math.max(0, ((bx - ax) * (y - ay) - (x - ax) * (by - ay)) / area));
				const wa = 1 - wb - wc;
				for (let k = 0; k < this.count; k++)
					this.#values[k] =
						wa * colors[a * this.count + k]! +
						wb * colors[b * this.count + k]! +
						wc * colors[c * this.count + k]!;
				const at = row * width + column;
				this.color(this.#values, rgb, at * 3);
				alpha[at] = 255;
			}
		}
	}

	/** Paints the patch whose points start at `patch * 32` of `points` (in pixels). */
	patch(points: Float64Array, mesh: PatchMesh, patch: number) {
		const { count } = this;
		const x = points.subarray(patch * 32, patch * 32 + 32);
		let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
		for (let index = 0; index < 32; index += 2) {
			x0 = Math.min(x0, x[index]!);
			x1 = Math.max(x1, x[index]!);
			y0 = Math.min(y0, x[index + 1]!);
			y1 = Math.max(y1, x[index + 1]!);
		}
		this.budget.left -= TRIANGLE;
		if (!(x1 >= 0 && y1 >= 0 && x0 <= this.raster.width && y0 <= this.raster.height)) return;
		// The longest way across the control points, along u (the rows of points) and along v.
		const across = (step: number, next: number) => {
			let longest = 0;
			for (let line = 0; line < 4; line++) {
				let length = 0;
				for (let at = 0; at < 3; at++) {
					const [p, q] = [(line * next + at * step) * 2, (line * next + (at + 1) * step) * 2];
					length += Math.hypot(x[q]! - x[p]!, x[q + 1]! - x[p + 1]!);
				}
				longest = Math.max(longest, length);
			}
			return Math.min(MAX_CELLS, Math.max(1, Math.ceil(longest / CELL)));
		};
		const [us, vs] = [across(4, 1), across(1, 4)];
		const [bu, bv] = [bernstein(us), bernstein(vs)];
		const columns = us + 1;
		this.budget.left -= columns * (vs + 1) * 32;
		if (this.budget.left < 0) return;
		const grid = new Float64Array(columns * (vs + 1) * 2);
		const colors = new Float64Array(columns * (vs + 1) * count);
		const corner = (index: number, k: number) => mesh.colors[(patch * 4 + index) * count + k]!;
		for (let v = 0; v <= vs; v++)
			for (let u = 0; u <= us; u++) {
				const at = v * columns + u;
				for (let i = 0; i < 4; i++)
					for (let j = 0; j < 4; j++) {
						const weight = bu[u * 4 + i]! * bv[v * 4 + j]!;
						grid[at * 2]! += weight * x[(i * 4 + j) * 2]!;
						grid[at * 2 + 1]! += weight * x[(i * 4 + j) * 2 + 1]!;
					}
				const [s, t] = [u / us, v / vs];
				for (let k = 0; k < count; k++)
					colors[at * count + k] =
						(1 - s) * ((1 - t) * corner(0, k) + t * corner(1, k)) +
						s * ((1 - t) * corner(3, k) + t * corner(2, k));
			}
		for (let v = 0; v < vs; v++)
			for (let u = 0; u < us; u++) {
				const at = v * columns + u;
				this.triangle(grid, colors, at, at + 1, at + columns);
				this.triangle(grid, colors, at + 1, at + columns, at + columns + 1);
			}
	}
}

/** The four cubic weights at each of `steps + 1` places from 0 to 1. */
function bernstein(steps: number): Float64Array {
	const out = new Float64Array((steps + 1) * 4);
	for (let step = 0; step <= steps; step++) {
		const t = step / steps;
		const s = 1 - t;
		out.set([s * s * s, 3 * s * s * t, 3 * s * t * t, t * t * t], step * 4);
	}
	return out;
}

/** The points of a mesh mapped by `m`, and the box around them. */
export function meshPoints(mesh: Mesh, m: Matrix) {
	const points = new Float64Array(mesh.points.length);
	const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
	for (let index = 0; index < points.length; index += 2) {
		const [x, y] = apply(m, mesh.points[index]!, mesh.points[index + 1]!);
		points[index] = x;
		points[index + 1] = y;
		box.x0 = Math.min(box.x0, x);
		box.y0 = Math.min(box.y0, y);
		box.x1 = Math.max(box.x1, x);
		box.y1 = Math.max(box.y1, y);
	}
	return { points, box };
}

/**
 * Paints `mesh` into `raster`, its points already in pixels; `count` values make a colour. False
 * when the budget ran out before it was finished.
 */
export function paintMesh(
	mesh: Mesh,
	points: Float64Array,
	raster: MeshRaster,
	count: number,
	color: MeshColor,
	budget: { left: number },
): boolean {
	const painter = new Painter(raster, count, color, budget);
	if (mesh.kind === 'patches')
		for (let patch = 0; patch * 32 < points.length && budget.left >= 0; patch++)
			painter.patch(points, mesh, patch);
	else
		for (let at = 0; at < mesh.triangles.length && budget.left >= 0; at += 3)
			painter.triangle(
				points,
				mesh.colors,
				mesh.triangles[at]!,
				mesh.triangles[at + 1]!,
				mesh.triangles[at + 2]!,
			);
	return budget.left >= 0;
}
