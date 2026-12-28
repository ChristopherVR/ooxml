/** The outlines of the flat parts of a solid as path data. */
import type { VisioShape, VisioStyle } from '../model';
import type { SolidRender } from '../scene-3d';
import { polygonData, type Point2 } from '../solid-3d';
import { reliefBands, type Band } from './relief-field';
import { roundStroke } from './relief-stroke';
import { bodyOf, flat, shrunk, type Body } from './solid-body';

export interface SolidPath {
	d: string;
	/** A color, or `fill` or `line` for the paint of the shape. */
	fill: string;
	opacity: number;
	/** How its color changes along it, instead of `fill`. */
	shade?: SolidShade | undefined;
	/** A line in the same color, or a thin outline in `fill` alone where `hollow`. */
	stroke?: number;
	hollow?: true;
	/** Parts of the path that lie on each other are one area. */
	joined?: true;
}
/** A color that changes evenly from one place to another. */
export interface SolidShade {
	from: Point2;
	to: Point2;
	colors: readonly [string, string];
}

/** The fill and the line at the size they have on a solid (`shrunk`), seen at a height of `z`. */
export function basePaths(
	{ area, line, stroke }: Body,
	bands: readonly Band[],
	{ fillOpacity, lineOpacity }: VisioStyle,
	at: (p: Point2, z: number) => Point2,
	z = 0,
): SolidPath[] {
	if (stroke) {
		const pieces = area.fills.map((edges) =>
			polygonData(
				edges.map(({ from }) => at(from, z)),
				true,
			),
		);
		return [{ d: pieces.join(' '), fill: 'line', opacity: lineOpacity, joined: true }];
	}
	const width = line?.width ?? 0;
	const outer = bands.map(({ start, stop }) => [start(0), stop(0)] as const);
	const { cx, cy, kx, ky } = shrunk(outer.flat(), width);
	const small = (p: Point2) => at({ x: cx + (p.x - cx) * kx, y: cy + (p.y - cy) * ky }, z);
	const whole = joined(area.edges.map(({ from, to }) => [small(from), small(to)] as const));
	const fill: SolidPath = { d: whole, fill: 'fill', opacity: fillOpacity };
	if (!width) return [fill];
	const within = reliefBands(area.edges, width / 2, width);
	// A line wider than what it runs around has an inner edge that is no outline.
	if (within.some((band) => band.end < width)) return [];
	const inner = within.map(({ start, stop }) => [small(start(width)), small(stop(width))] as const);
	const around = outer.map(([p, q]) => [at(p, z), at(q, z)] as const);
	return [fill, { d: `${joined(around)} ${joined(inner)}`, fill: 'line', opacity: lineOpacity }];
}

/** A flat shape seen with a perspective: its line is wider where it is nearer. */
export function perspectivePaths(
	shape: VisioShape,
	{ projection }: SolidRender,
): SolidPath[] | undefined {
	const { style, geometry } = shape;
	const { fill, linePattern, lineCompound, lineWidth, lineCap, startArrow, endArrow } = style;
	const lines = geometry.filter((section) => section.stroke);
	if (linePattern !== 1 || lineCompound || startArrow || endArrow || !lines.length)
		return undefined;
	if (geometry.some(({ pattern }) => pattern)) return undefined;
	const at = (p: Point2) => projection.point(p.x, p.y);
	const round = lineCap !== 'butt' && lineCap !== 'square';
	const paths = lines.flatMap((section) => flat(section.path));
	const pieces = lineCap === 'square' ? undefined : roundStroke(paths, lineWidth, round);
	if (!pieces) return undefined;
	const body =
		fill === 'none'
			? undefined
			: bodyOf({ ...shape, style: { ...style, linePattern: 0 } }, { pairs: 1e6 });
	const base: SolidPath[] = [];
	if (body) {
		const area = joined(body.area.edges.map(({ from, to }) => [at(from), at(to)] as const));
		base.push({ d: area, fill: 'fill', opacity: style.fillOpacity });
	}
	const line = pieces.map((points) => polygonData(points.map(at), true)).join(' ');
	base.push({ d: line, fill: 'line', opacity: style.lineOpacity, joined: true });
	return base;
}
/** Edges that follow each other as outlines. */
function joined(edges: readonly (readonly [Point2, Point2])[]): string {
	const key = ({ x, y }: Point2) => `${Math.round(x * 1e6)} ${Math.round(y * 1e6)}`;
	const from = new Map<string, number[]>();
	for (const [i, [a]] of edges.entries()) {
		const list = from.get(key(a));
		if (list) list.push(i);
		else from.set(key(a), [i]);
	}
	const used = new Set<number>();
	const outlines: string[] = [];
	for (const i of edges.keys()) {
		if (used.has(i)) continue;
		const points: Point2[] = [];
		for (let next: number | undefined = i; next !== undefined && !used.has(next);) {
			used.add(next);
			const [a, b]: readonly [Point2, Point2] = edges[next]!;
			points.push(a);
			next = from.get(key(b))?.find((other) => !used.has(other));
			if (next === undefined && key(b) !== key(points[0]!)) points.push(b);
		}
		if (points.length > 1) outlines.push(polygonData(points, true));
	}
	return outlines.join(' ');
}
