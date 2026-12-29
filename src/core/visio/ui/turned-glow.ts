import { invertAffine } from '../../geometry/affine-point';
import { strokeOutline } from '../../geometry/stroke-outline';
import type { VisioMatrix } from '../model';
import { placedProjection, planeMatrix, type SolidRender } from '../scene-3d';
import { flattenPath, projectPathData, type Projection } from '../solid-3d';
import { MAX_CUTS } from './effect-budget';
import { dashesOf } from './glow-ends';
import { moveVisioPath, type VisioBox } from './path-box';
import { readVisioTransform } from './shape-box';

/**
 * The plane in which Visio 16 widens and blurs the glow of a shape turned in 3-D: that of the shape, and
 * for one with a bevel or a depth the plane of its back.
 */
export interface GlowPlane<Arrows> {
	/** From the plane to where the shape is drawn; with a perspective, as near its centre. */
	matrix: VisioMatrix;
	/** The outlines that were drawn as they lie in the plane, and their arrowheads. */
	paths: SVGPathElement[];
	arrows: ReadonlyMap<SVGPathElement, Arrows>;
	/**
	 * The paths of the glow as `matrix` has to show them: with a perspective they are areas, wider
	 * where they are nearer. They stay as they are once too much was cut.
	 */
	turn: (paths: SVGPathElement[], budget: { cut: number }) => SVGPathElement[];
	/** The room something in `box` of the plane takes there. */
	room: (box: VisioBox) => VisioBox;
}

type Point = readonly [x: number, y: number];
/** What maps the corners of the unit square to four points, as nine numbers, row by row. */
function squareTo([a, b, c, d]: readonly [Point, Point, Point, Point]): number[] {
	const [dx1, dx2, dx3] = [b[0] - c[0], d[0] - c[0], a[0] - b[0] + c[0] - d[0]];
	const [dy1, dy2, dy3] = [b[1] - c[1], d[1] - c[1], a[1] - b[1] + c[1] - d[1]];
	const whole = dx1 * dy2 - dx2 * dy1;
	const [g, h] = [(dx3 * dy2 - dx2 * dy3) / whole, (dx1 * dy3 - dx3 * dy1) / whole];
	return [
		...[b[0] - a[0] + g * b[0], d[0] - a[0] + h * d[0], a[0]],
		...[b[1] - a[1] + g * b[1], d[1] - a[1] + h * d[1], a[1]],
		...[g, h, 1],
	];
}
const through = (m: readonly number[], x: number, y: number): Point => {
	const w = m[6]! * x + m[7]! * y + m[8]!;
	return [(m[0]! * x + m[1]! * y + m[2]!) / w, (m[3]! * x + m[4]! * y + m[5]!) / w];
};
function inverse([a, b, c, d, e, f, g, h, i]: readonly number[]): number[] {
	return [
		...[e! * i! - f! * h!, c! * h! - b! * i!, b! * f! - c! * e!],
		...[f! * g! - d! * i!, a! * i! - c! * g!, c! * d! - a! * f!],
		...[d! * h! - e! * g!, b! * g! - a! * h!, a! * e! - b! * d!],
	];
}

/** A path that looks like `path` but for some attributes. */
function another(path: SVGPathElement, changes: Record<string, string | null>): SVGPathElement {
	const copy = path.cloneNode() as SVGPathElement;
	for (const [name, value] of Object.entries(changes))
		if (value === null) copy.removeAttribute(name);
		else copy.setAttribute(name, value);
	return copy;
}

/** Undefined for a shape seen from its edge, or so near that the camera is in it. */
export function glowPlane<Arrows>(
	size: { width: number; height: number },
	solid: SolidRender,
	paths: readonly SVGPathElement[],
	arrows: ReadonlyMap<SVGPathElement, Arrows>,
): GlowPlane<Arrows> | undefined {
	const { projection, behind } = solid;
	const rear = behind ? placedProjection(projection, [1, 0, 0, 1, 0, 0], -behind) : projection;
	const matrix = planeMatrix(size, { projection: rear });
	const back = invertAffine(matrix);
	if (!back) return undefined;
	const [width, height] = [Math.abs(size.width) || 1, Math.abs(size.height) || 1];
	const at = (x: number, y: number, own = projection): Point => {
		const point = own.point(x, y);
		return [point.x, point.y];
	};
	const corners = [at(0, 0), at(width, 0), at(width, height), at(0, height)] as const;
	const unproject = inverse(squareTo(corners));
	const onPlane = (x: number, y: number) => {
		const [u, v] = through(unproject, x, y);
		return { x: u * width, y: v * height };
	};
	// The camera does not let anything pass it, and then no such map exists.
	const [middleX, middleY] = at(width / 2, height / 2);
	const middle = onPlane(middleX, middleY);
	const miss = Math.hypot(middle.x - width / 2, middle.y - height / 2);
	if (!(miss < 1e-3 * Math.max(width, height))) return undefined;
	/** Where a point of the plane has to be for `matrix` to show it where it is seen. */
	const seen = (x: number, y: number) => {
		const [px, py] = at(x, y, rear);
		return { x: back[0] * px + back[2] * py + back[4], y: back[1] * px + back[3] * py + back[5] };
	};
	const moved = (path: string, point: Projection['point']) =>
		projectPathData(path, { ...projection, point });
	const turned = (path: SVGPathElement): SVGPathElement[] | undefined => {
		const value = (name: string) => path.getAttribute(name);
		const place = value('transform');
		const d = value('d') ?? '';
		const own = place ? moveVisioPath(d, readVisioTransform(place)) : d;
		const fill = value('fill') !== 'none';
		const color = value(fill ? 'fill' : 'stroke') ?? '';
		const area = fill ? moved(own, seen) : undefined;
		const plain = { transform: null, 'stroke-width': null, 'stroke-dasharray': null };
		const still = { ...plain, fill: color, stroke: 'none' };
		const parts = area ? [another(path, { ...still, d: area })] : [];
		const line = value('stroke') === 'none' ? 0 : Number(value('stroke-width'));
		if (!(line > 0)) return parts;
		const lines = (flattenPath(own) ?? []).map(({ points, closed }) => ({
			points: points.map(({ x, y }) => [x, y] as const),
			closed,
		}));
		const dashes = {
			dash: dashesOf(path) ?? [],
			dashPhase: Number(value('stroke-dashoffset')),
		};
		const cap = value('stroke-linecap') === 'round' ? 1 : 0;
		const style = { width: line, cap, join: 1, miterLimit: 1, ...dashes };
		// A blur hides far more than this.
		const polygons = strokeOutline(lines, style, line / 50);
		if (!polygons) return undefined;
		const points = (polygon: readonly Point[]) =>
			polygon.map(([x, y]) => {
				const point = seen(x, y);
				return `${Number(point.x.toFixed(5))} ${Number(point.y.toFixed(5))}`;
			});
		const outline = polygons.map((polygon) => `M ${points(polygon).join(' L ')} Z`).join(' ');
		return [...parts, another(path, { ...still, d: outline, 'fill-rule': 'nonzero' })];
	};
	const flat = paths.map((path) =>
		another(path, { d: moved(path.getAttribute('d') ?? '', onPlane) ?? '' }),
	);
	return {
		matrix,
		paths: flat,
		arrows: new Map(
			paths.flatMap((path, index) =>
				arrows.has(path) ? [[flat[index]!, arrows.get(path)!] as const] : [],
			),
		),
		turn: (outlines, budget) =>
			outlines.flatMap((path) => {
				const parts = projection.perspective && budget.cut < MAX_CUTS ? turned(path) : undefined;
				for (const part of parts ?? []) budget.cut += part.getAttribute('d')!.length;
				return parts ?? [path];
			}),
		room(box) {
			if (!projection.perspective) return box;
			const xs = [box[0], box[2]].flatMap((x) => [seen(x, box[1]), seen(x, box[3])]);
			const [x, y] = [xs.map((point) => point.x), xs.map((point) => point.y)];
			return [Math.min(...x), Math.min(...y), Math.max(...x), Math.max(...y)];
		},
	};
}
