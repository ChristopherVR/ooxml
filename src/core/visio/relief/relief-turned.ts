import type { Projection } from '../solid-3d';
import { between, type BevelSurface } from './bevel-profiles';
import { newLit } from './light-rigs';
import { FACE, facingAt, OUTSIDE, type Band, type Box, type ReliefBudget } from './relief-field';
import {
	addPlace,
	addRim,
	behindRim,
	FINER,
	newCanvas,
	type Canvas,
	type Relief,
} from './relief-paint';

/** A corner of the surface: where it is in the plane of the shape, and how high above that. */
interface Corner {
	x: number;
	y: number;
	z: number;
	/** How far inside the outer edge it is, and its share of the way along that edge. */
	t: number;
	share: number;
}
/** The same corner in the picture: columns and rows, how large things are there, and how near. */
interface Seen extends Corner {
	column: number;
	row: number;
	scale: number;
	near: number;
}
/** What a place of a triangle shows, in the order the triangle is told it. */
type Paint = (x: number, y: number, z: number, t: number, share: number, at: number) => boolean;

/**
 * A beveled shape turned in 3-D, seen by its camera: the bands of the bevel, the face and the back
 * are projected and the nearest of them shows. Undefined when it costs more than is left.
 */
export function paintTurned(
	relief: Relief,
	bands: readonly Band[],
	surface: BevelSurface,
	projection: Projection,
	budget: ReliefBudget,
	whole: boolean,
): { canvas: Canvas; box: Box } | undefined {
	const { request, field, width, height, light } = relief;
	const steep = height / width;
	const scale = field.scale;
	const lift = (t: number) => relief.rise(t) - height;
	const radius = (request.contour?.width ?? 0) / 2;
	const floor = (request.floor ?? -Infinity) - 1e-6 * height;
	const [across, along] = [field.columns / scale, field.rows / scale];
	const box = turnedBox(
		{ x: field.x, y: field.y, width: across, height: along },
		height,
		projection,
	);
	const [columns, rows] = [Math.ceil(box.width * scale), Math.ceil(box.height * scale)];
	const places = columns * rows;
	if (!(places > 0 && places <= budget.places)) return undefined;
	budget.places -= places;
	const nearest = new Float32Array(places).fill(-Infinity);
	const shown = new Float32Array(places * 4);
	const see = (corner: Corner): Seen => {
		const { x, y, z } = corner;
		const p = projection.point(x, y, z);
		const large = projection.scale(x, y, z);
		return {
			...corner,
			column: (p.x - box.x) * scale - 0.5,
			row: (p.y - box.y) * scale - 0.5,
			scale: large,
			near: projection.perspective ? large : projection.depth(x, y, z),
		};
	};
	/** Paints what is nearer than all before it at the places of a triangle. */
	const triangle = (a: Seen, b: Seen, c: Seen, paint: Paint) => {
		const area = (b.column - a.column) * (c.row - a.row) - (c.column - a.column) * (b.row - a.row);
		if (!Number.isFinite(1 / area)) return true;
		const low = Math.max(0, Math.ceil(Math.min(a.row, b.row, c.row)));
		const high = Math.min(rows - 1, Math.floor(Math.max(a.row, b.row, c.row)));
		budget.visits -= Math.max(0, high - low + 1) + Math.min(places, Math.abs(area) / 2) + 4;
		if (budget.visits < 0) return false;
		const [ax, bx, cx] = [a.x * a.scale, b.x * b.scale, c.x * c.scale];
		const [ay, by, cy] = [a.y * a.scale, b.y * b.scale, c.y * c.scale];
		const [az, bz, cz] = [a.z * a.scale, b.z * b.scale, c.z * c.scale];
		const [at0, bt, ct] = [a.t * a.scale, b.t * b.scale, c.t * c.scale];
		const [as, bs, cs] = [a.share * a.scale, b.share * b.scale, c.share * c.scale];
		for (let row = low; row <= high; row++) {
			const [left, right] = span([a, b, c], row, columns - 1);
			for (let column = left; column <= right; column++) {
				const u =
					((b.column - column) * (c.row - row) - (c.column - column) * (b.row - row)) / area;
				const v =
					((c.column - column) * (a.row - row) - (a.column - column) * (c.row - row)) / area;
				const w = 1 - u - v;
				const at = row * columns + column;
				const near = u * a.near + v * b.near + w * c.near;
				if (near <= nearest[at]!) continue;
				// Shares of the picture count by how large things are there.
				const sum = u * a.scale + v * b.scale + w * c.scale;
				const x = (u * ax + v * bx + w * cx) / sum;
				const y = (u * ay + v * by + w * cy) / sum;
				const z = (u * az + v * bz + w * cz) / sum;
				if (z < floor) continue;
				const t = (u * at0 + v * bt + w * ct) / sum;
				if (paint(x, y, z, t, (u * as + v * bs + w * cs) / sum, at)) nearest[at] = near;
			}
		}
		return true;
	};
	const depthAt = (x: number, y: number): number => {
		const column = Math.floor((x - field.x) * scale);
		const row = Math.floor((y - field.y) * scale);
		if (column < 0 || row < 0 || column >= field.columns || row >= field.rows) return OUTSIDE;
		return field.depth[row * field.columns + column]!;
	};
	const lit = newLit();
	const { eye, perspective } = projection;
	let [lastX, lastY, lastZ] = [NaN, NaN, NaN];
	/** Paints a place of the surface that faces (nx, ny, nz), not one unit long. */
	const finish: (...place: [...Parameters<Paint>, nx: number, ny: number, nz: number]) => void = (
		x,
		y,
		z,
		t,
		_share,
		at,
		nx,
		ny,
		nz,
	) => {
		// Without a perspective the viewer is in the same direction everywhere.
		if (perspective || nx !== lastX || ny !== lastY || nz !== lastZ) {
			const [vx, vy, vz] = [eye.x - x, eye.y - y, eye.z - z];
			const far = Math.sqrt(vx * vx + vy * vy + vz * vz) || 1;
			const long = Math.sqrt(nx * nx + ny * ny + nz * nz);
			light(nx / long, ny / long, nz / long, vx / far, vy / far, vz / far, lit);
			lastX = nx;
			lastY = ny;
			lastZ = nz;
		}
		shown[4 * at] = shown[4 * at + 1] = shown[4 * at + 2] = shown[4 * at + 3] = 0;
		addPlace(shown, 4 * at, relief, x, y, t, lit, whole);
	};
	/** A flat part of the whole shape at one height: its face or its back. */
	const plane = (z: number, nz: 1 | -1, covers: (depth: number) => boolean): boolean => {
		const [x0, x1] = [field.x, field.x + field.columns / scale];
		const [y0, y1] = [field.y, field.y + field.rows / scale];
		const corner = (x: number, y: number) => see({ x, y, z, t: 0, share: 0 });
		const [a, b, c, d] = [corner(x0, y0), corner(x1, y0), corner(x1, y1), corner(x0, y1)];
		const paint: Paint = (x, y, _z, _t, _share, at) => {
			const depth = depthAt(x, y);
			if (!covers(depth)) return false;
			finish(x, y, z, depth, 0, at, 0, 0, nz);
			return true;
		};
		return triangle(a, b, c, paint) && triangle(a, c, d, paint);
	};
	const inside = width - 1 / scale;
	if (eye.z > lift(width) && !plane(lift(width), 1, (t) => t !== OUTSIDE && t >= inside))
		return undefined;
	if (eye.z < -height && !request.deep && !plane(-height, -1, (t) => t !== OUTSIDE))
		return undefined;

	const facing: [number, number] = [0, 0];
	const slack = 1.5 / scale;
	for (const { edge, end, start, stop } of bands) {
		let [slopes, low, high] = [surface.pieces[0]!, 0, 0];
		const paint: Paint = (x, y, z, t, share, at) => {
			// Of two bevels that run into each other the nearer edge has the place.
			const depth = depthAt(x, y);
			if (depth !== OUTSIDE && depth !== FACE && depth < t - slack) return false;
			if (
				t < radius &&
				behindRim(radius, t, z + height, (eye.x - x) * edge.x + (eye.y - y) * edge.y, eye.z - z)
			) {
				shown.fill(0, 4 * at, 4 * at + 4);
				addRim(shown, 4 * at, relief);
				return true;
			}
			facingAt(edge, share, facing);
			// Along a piece that is nearly upright the height tells more than the depth.
			const along = high === low ? 0 : (z - low) / (high - low);
			const rise = steep * between(slopes, Math.max(0, Math.min(1, along)));
			finish(x, y, z, t, share, at, -rise * facing[0], -rise * facing[1], 1);
			return true;
		};
		const across = (t: number, z = lift(t)) => {
			const [a, b] = [start(t), stop(t)];
			return [see({ ...a, z, t, share: 0 }), see({ ...b, z, t, share: 1 })] as const;
		};
		let before = across(0);
		for (const [i, corner] of surface.points.slice(1).entries()) {
			const t = Math.min(end, corner.t * width);
			// Two pieces can stand on the same place, one above the other.
			const next = across(t, t < end ? (corner.h - 1) * height : lift(t));
			slopes = surface.pieces[i]!;
			low = (surface.points[i]!.h - 1) * height;
			high = (corner.h - 1) * height;
			if (!triangle(before[0], before[1], next[1], paint)) return undefined;
			if (!triangle(before[0], next[1], next[0], paint)) return undefined;
			if (t >= end) break;
			before = next;
		}
	}
	const canvas = newCanvas(columns, rows);
	for (let row = 0; row < rows; row++) {
		const line = canvas.rows - 1 - Math.trunc(row / FINER);
		for (let column = 0; column < columns; column++) {
			const [from, to] = [
				4 * (row * columns + column),
				4 * (line * canvas.columns + Math.trunc(column / FINER)),
			];
			for (let c = 0; c < 4; c++) canvas.values[to + c]! += shown[from + c]!;
		}
	}
	return {
		canvas,
		box: {
			x: box.x,
			y: box.y,
			width: (canvas.columns * FINER) / scale,
			height: (canvas.rows * FINER) / scale,
		},
	};
}

/** The columns of a row that a triangle covers. */
function span(corners: readonly Seen[], row: number, last: number): [number, number] {
	let [left, right] = [Infinity, -Infinity];
	for (const [i, a] of corners.entries()) {
		const b = corners[(i + 1) % 3]!;
		if (Math.min(a.row, b.row) > row || Math.max(a.row, b.row) < row) continue;
		const at =
			a.row === b.row
				? a.column
				: a.column + ((row - a.row) / (b.row - a.row)) * (b.column - a.column);
		left = Math.min(left, at, a.row === b.row ? b.column : at);
		right = Math.max(right, at, a.row === b.row ? b.column : at);
	}
	return [Math.max(0, Math.ceil(left - 1e-6)), Math.min(last, Math.floor(right + 1e-6))];
}

/** Where a solid over `box` can reach in the picture. */
export function turnedBox(
	{ x: x0, y: y0, width, height: up }: Box,
	height: number,
	projection: Projection,
): Box {
	const [x1, y1] = [x0 + width, y0 + up];
	const corners = [x0, x1].flatMap((x) =>
		[y0, y1].flatMap((y) => [0, -height].map((z) => projection.point(x, y, z))),
	);
	const [xs, ys] = [corners.map((p) => p.x), corners.map((p) => p.y)];
	const [x, y] = [Math.min(...xs), Math.min(...ys)];
	return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
}
