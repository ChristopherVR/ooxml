import type { VisioMatrix } from '../model';
import type { VisioBox } from '../ui/path-box';
import { polygonData, type Point2, type Projection } from '../solid-3d';

/** A triangle of a flat drawing, and the matrix that takes its corners to where they are seen. */
export interface ConvergingCell {
	clip: string;
	matrix: VisioMatrix;
}
/** How far from its place a point may be drawn, in inches: a fifth of a pixel. */
const ERROR = 1 / 500;
/** The most columns and rows together, for the drawing is shown twice for each. */
const MAX_CELLS = 150;
/** How far triangles that lap reach over each other in inches, so that no seam shows. */
const OVERLAP = 1 / 384;

/**
 * Text and pictures on a shape seen with a perspective. No matrix makes a drawing converge, so it is
 * shown in triangles that meet at their corners, as many as it takes for each to be nearly right.
 * `unit` is how many inches one local unit measures. With `lap` they reach over each other, for what
 * cannot add them up. Undefined where one matrix is right as it is.
 */
export function convergingCells(
	projection: Projection,
	[left, bottom, right, top]: VisioBox,
	unit: number,
	lap: boolean,
): ConvergingCell[] | undefined {
	const [width, height] = [right - left, top - bottom];
	if (!projection.perspective || !(width > 0 && height > 0)) return undefined;
	const at = (u: number, v: number): Point2 =>
		projection.point(left + u * width, bottom + v * height);
	/** How far the middle between two places is from the middle of where they are seen. */
	const bend = (u: number, v: number, du: number, dv: number): number => {
		const [p, q, middle] = [at(u, v), at(u + du, v + dv), at(u + du / 2, v + dv / 2)];
		return Math.hypot((p.x + q.x) / 2 - middle.x, (p.y + q.y) / 2 - middle.y) * unit;
	};
	const corners = [0, 0.5, 1];
	const worst = (du: number, dv: number): number =>
		Math.max(
			...corners.flatMap((u) => corners.map((v) => bend(u * (1 - du), v * (1 - dv), du, dv))),
		);
	let [columns, rows] = [1, 1];
	for (;;) {
		const [across, along] = [worst(1 / columns, 0), worst(0, 1 / rows)];
		if (!(Math.max(across, along, worst(1 / columns, 1 / rows)) > ERROR)) break;
		if ((columns + 1) * rows > MAX_CELLS || columns * (rows + 1) > MAX_CELLS) break;
		if (across === along ? width / columns > height / rows : across > along) columns++;
		else rows++;
	}
	const cells: ConvergingCell[] = [];
	const over = lap ? OVERLAP / unit : 0;
	for (let i = 0; i < columns; i++)
		for (let j = 0; j < rows; j++) {
			const corner = (a: number, b: number): Point2 => ({
				x: left + ((i + a) * width) / columns,
				y: bottom + ((j + b) * height) / rows,
			});
			for (const triangle of [
				[corner(0, 0), corner(1, 0), corner(1, 1)],
				[corner(0, 0), corner(1, 1), corner(0, 1)],
			] as const) {
				const matrix = between(triangle, projection);
				if (matrix) cells.push({ clip: polygonData(wider(triangle, over), true), matrix });
			}
		}
	return cells;
}

type Triangle = readonly [Point2, Point2, Point2];

/** The matrix that takes a triangle to where its corners are seen. */
function between([a, b, c]: Triangle, { point }: Projection): VisioMatrix | undefined {
	const [p, q, r] = [point(a.x, a.y), point(b.x, b.y), point(c.x, c.y)];
	const [ux, uy, vx, vy] = [b.x - a.x, b.y - a.y, c.x - a.x, c.y - a.y];
	const area = ux * vy - uy * vx;
	const along = (from: number, to: number, last: number): [number, number] => [
		((to - from) * vy - (last - from) * uy) / area,
		((last - from) * ux - (to - from) * vx) / area,
	];
	const [xx, xy] = along(p.x, q.x, r.x);
	const [yx, yy] = along(p.y, q.y, r.y);
	const matrix: VisioMatrix = [
		xx,
		yx,
		xy,
		yy,
		p.x - xx * a.x - xy * a.y,
		p.y - yx * a.x - yy * a.y,
	];
	return matrix.every(Number.isFinite) ? matrix : undefined;
}

/** A triangle with its sides moved outwards. */
function wider([a, b, c]: Triangle, by: number): Point2[] {
	const [bc, ca, ab] = [
		Math.hypot(b.x - c.x, b.y - c.y),
		Math.hypot(c.x - a.x, c.y - a.y),
		Math.hypot(a.x - b.x, a.y - b.y),
	];
	const around = bc + ca + ab;
	const x = (bc * a.x + ca * b.x + ab * c.x) / around;
	const y = (bc * a.y + ca * b.y + ab * c.y) / around;
	const inside = Math.abs((b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x)) / around;
	const scale = 1 + by / inside;
	return [a, b, c].map((p) => ({ x: x + (p.x - x) * scale, y: y + (p.y - y) * scale }));
}
