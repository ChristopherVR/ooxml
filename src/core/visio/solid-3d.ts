/**
 * Perspective projection and extrusion of a flat shape turned by Visio's 3-D Rotation, DOM-free.
 *
 * The rotation order and signs were fitted to Visio 16's raster export: a point (x, y, z) in the
 * shape's y-up frame turns about the vertical axis by RotationXAngle (positive brings the right
 * side towards the viewer), then about the horizontal axis by RotationYAngle (positive brings the
 * top towards the viewer), then in the picture plane by RotationZAngle (counter-clockwise).
 * `Perspective` is the camera's field of view: a point `z` nearer the viewer is scaled by
 * f / (f - z) with f = 6.36 in / tan(fov / 2), a distance independent of the shape's size that was
 * measured at 30, 60 and 100 degrees (Visio clamps the field of view at 120 degrees). Extrusion
 * (`BevelDepthSize`) runs away from the viewer behind the shape, so its side faces are the quads
 * between the front outline and the back outline. `extrudePaths` gives those in the default light;
 * what is drawn takes them from `relief/solid-parts.ts`, in the light and the material of the shape.
 */
import { wallsAround, type WallBudget } from './extrusion-walls';
import { parsePath } from '../geometry/absolute-svg-path';

export interface Point2 {
	x: number;
	y: number;
}
export interface Point3 extends Point2 {
	z: number;
}
export interface Turn3d {
	x: number;
	y: number;
	z: number;
	perspective: number;
}
export const VISIO_PERSPECTIVE_LIMIT = (120 * Math.PI) / 180;
/** Camera distance in inches at a field of view of 90 degrees. */
export const VISIO_CAMERA_INCHES = 6.36;
const CURVE_STEPS = 12;
/** Stands in for the infinite camera distance of a parallel projection. */
const PARALLEL_EYE = 1e7;

export interface Projection {
	/** The picture position of the shape point (x, y) lifted by `z` towards the viewer. */
	point(x: number, y: number, z?: number): Point2;
	/** Distance towards the viewer of the same point; larger is nearer. */
	depth(x: number, y: number, z?: number): number;
	/** How much larger the same point is drawn than one at the centre; 1 without perspective. */
	scale(x: number, y: number, z?: number): number;
	/** Where the viewer is in the shape's own frame (very far away without perspective). */
	eye: Point3;
	/** Whether nearer parts are drawn larger, which no matrix can do. */
	perspective: boolean;
}

/** `unit` is how many inches one local unit measures; `centre` is the turning point. */
export function createProjection(turn: Turn3d, centre: Point2, unit = 1): Projection {
	const [ca, sa] = [Math.cos(turn.x), Math.sin(turn.x)];
	const [cb, sb] = [Math.cos(turn.y), Math.sin(turn.y)];
	const [cc, sc] = [Math.cos(turn.z), Math.sin(turn.z)];
	const fov = Math.min(Math.max(turn.perspective, 0), VISIO_PERSPECTIVE_LIMIT);
	const camera = fov > 0.001 ? VISIO_CAMERA_INCHES / Math.tan(fov / 2) / (unit || 1) : undefined;
	const distance = camera ?? PARALLEL_EYE;
	const turned = (x: number, y: number, z: number) => {
		const x1 = x * ca - z * sa;
		const z1 = x * sa + z * ca;
		return { x: x1, y: y * cb - z1 * sb, z: y * sb + z1 * cb };
	};
	const nearness = (z: number) =>
		camera === undefined ? 1 : camera / Math.max(camera - z, camera * 0.05);
	return {
		point(x, y, z = 0) {
			const t = turned(x - centre.x, y - centre.y, z);
			const scale = nearness(t.z);
			const [px, py] = [t.x * scale, t.y * scale];
			return { x: centre.x + cc * px - sc * py, y: centre.y + sc * px + cc * py };
		},
		depth: (x, y, z = 0) => turned(x - centre.x, y - centre.y, z).z,
		scale: (x, y, z = 0) => nearness(turned(x - centre.x, y - centre.y, z).z),
		eye: {
			x: centre.x + distance * sa * cb,
			y: centre.y + distance * sb,
			z: distance * ca * cb,
		},
		perspective: camera !== undefined,
	};
}

export interface FlatSubpath {
	points: Point2[];
	closed: boolean;
}
/** Path data flattened to polylines, each curve or arc in some `steps`; undefined if malformed. */
export function flattenPath(d: string, steps = CURVE_STEPS): FlatSubpath[] | undefined {
	const segments = parsePath(d);
	if (!segments) return undefined;
	const result: FlatSubpath[] = [];
	let current: FlatSubpath | undefined;
	for (const segment of segments) {
		if (segment.t === 'M') {
			current = { points: [{ x: segment.x, y: segment.y }], closed: false };
			result.push(current);
		} else if (!current) return undefined;
		else if (segment.t === 'L') current.points.push({ x: segment.x, y: segment.y });
		else if (segment.t === 'Z') {
			current.closed = true;
			const first = current.points[0]!;
			current = { points: [first], closed: false };
			// A segment after Z continues from the start without a new M.
			result.push(current);
		} else {
			const from = current.points[current.points.length - 1]!;
			for (let step = 1; step <= steps; step++) {
				const t = step / steps;
				const u = 1 - t;
				const [a, b, c, e] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
				current.points.push({
					x: a * from.x + b * segment.x1 + c * segment.x2 + e * segment.x,
					y: a * from.y + b * segment.y1 + c * segment.y2 + e * segment.y,
				});
			}
		}
	}
	// Visio geometry often closes a filled outline by returning to its start without a Z.
	for (const sub of result) {
		const [first, last] = [sub.points[0]!, sub.points[sub.points.length - 1]!];
		if (
			sub.points.length > 3 &&
			Math.abs(first.x - last.x) < 1e-9 &&
			Math.abs(first.y - last.y) < 1e-9
		)
			sub.closed = true;
	}
	return result.filter((sub) => sub.closed || sub.points.length > 1);
}

const fixed = (value: number) => String(Math.round(value * 1e5) / 1e5);
export const polygonData = (points: readonly Point2[], closed: boolean) =>
	`${points.map((p, i) => `${i ? 'L' : 'M'} ${fixed(p.x)} ${fixed(p.y)}`).join(' ')}${closed ? ' Z' : ''}`;
/** The path projected point by point, as polylines; curves are flattened. */
export function projectPathData(d: string, projection: Projection): string | undefined {
	const subpaths = flattenPath(d);
	if (!subpaths) return undefined;
	return subpaths
		.map((sub) =>
			polygonData(
				sub.points.map((p) => projection.point(p.x, p.y)),
				sub.closed,
			),
		)
		.join(' ');
}

export interface ExtrusionFace {
	points: Point2[];
	/** Brightness factor for the face colour: below 1 darkens, above 1 lightens. */
	shade: number;
	depth: number;
}
export interface Extrusion {
	/** Back outline (shape behind the front), one polygon per closed subpath. */
	back: Point2[][];
	/** Visible side faces, farthest first. */
	sides: ExtrusionFace[];
}
/**
 * Brightness of a side face against the extrusion colour under Visio's default light. The light
 * turns with the shape, so it depends only on the face's outward direction in the shape's own frame:
 * measured on cylinders at 16 rotations, where one direction kept its brightness within 0.04.
 */
const sideShade = (x: number, y: number) =>
	Math.max(0, 0.598 - 0.232 * x - 0.138 * y - 0.283 * (x * x - y * y) - 0.136 * x * y);
/**
 * Side faces of the shape pushed `depth` local units away from the viewer. `inside` adds the faces
 * that show only their inner side, for a front one can look through: Visio lights them from outside
 * (1) behind a translucent front and from inside (-1) when there is no fill. The paths are one area with
 * the even-odd rule.
 */
export function extrudePaths(
	paths: readonly string[],
	projection: Projection,
	depth: number,
	inside: -1 | 0 | 1 = 0,
	/** What the holes of all shapes on a page may cost together. */
	budget?: WallBudget,
): Extrusion | undefined {
	const sides: ExtrusionFace[] = [];
	const { eye } = projection;
	const outlines: Point2[][] = [];
	for (const d of paths) {
		const subpaths = flattenPath(d);
		if (!subpaths) return undefined;
		for (const sub of subpaths) {
			const points = [...sub.points];
			if (!sub.closed || points.length < 3) continue;
			// Drop the repeated closing point so no zero-length edge is produced.
			const first = points[0]!;
			const last = points[points.length - 1]!;
			if (Math.abs(first.x - last.x) < 1e-9 && Math.abs(first.y - last.y) < 1e-9) points.pop();
			outlines.push(points);
		}
	}
	const back = outlines.map((points) => points.map((p) => projection.point(p.x, p.y, -depth)));
	for (const { from: p, to: q, x, y } of wallsAround(outlines, budget)) {
		const inner = x * (eye.x - p.x) + y * (eye.y - p.y) <= 1e-3;
		if (inner && !inside) continue;
		sides.push({
			points: [
				projection.point(p.x, p.y),
				projection.point(q.x, q.y),
				projection.point(q.x, q.y, -depth),
				projection.point(p.x, p.y, -depth),
			],
			shade: inner ? sideShade(inside * x, inside * y) : sideShade(x, y),
			depth: projection.depth((p.x + q.x) / 2, (p.y + q.y) / 2, -depth / 2),
		});
	}
	sides.sort((a, b) => a.depth - b.depth);
	return { back, sides };
}
export const extrusionPathData = (polygons: readonly (readonly Point2[])[]): string =>
	polygons.map((points) => polygonData(points, true)).join(' ');

/**
 * The affine map that best fits the projection of a `width` x `height` box, as an SVG matrix over
 * local y-up coordinates [a, b, c, d, e, f] (x' = a*x + c*y + e, y' = b*x + d*y + f). A pinhole
 * projection is not affine, so this is the least-squares fit over the four corners: exact for a
 * parallel projection. For perspective, text and pictures stay upright inside the projected
 * outline but do not converge with it: the box centre is exact and the corners are off by the
 * fit's residual. Used where an SVG element can only take a matrix.
 */
export function projectionMatrix(
	projection: Projection,
	width: number,
	height: number,
): [number, number, number, number, number, number] {
	const [hw, hh] = [width / 2, height / 2];
	const corners = [
		[-1, -1],
		[1, -1],
		[1, 1],
		[-1, 1],
	] as const;
	const mapped = corners.map(([sx, sy]) => projection.point(hw + sx * hw, hh + sy * hh));
	// The box centre is the turning point, so the fit is anchored there.
	const mean = projection.point(hw, hh);
	// The corners are symmetric about the centre, so the x and y terms are uncorrelated.
	const fit = (pick: (p: Point2) => number) => {
		let [ax, ay] = [0, 0];
		corners.forEach(([sx, sy], i) => {
			const value = pick(mapped[i]!) - pick(mean);
			ax += sx * value;
			ay += sy * value;
		});
		return [ax / (4 * hw || 1), ay / (4 * hh || 1)] as const;
	};
	const [a, c] = fit((p) => p.x);
	const [b, d] = fit((p) => p.y);
	return [a, b, c, d, mean.x - a * hw - c * hh, mean.y - b * hw - d * hh];
}

const clampByte = (value: number) => Math.max(0, Math.min(255, Math.round(value)));
/** Scale a #rrggbb colour: below 1 darkens, above 1 lightens towards white. */
export function shadeColor(hex: string, factor: number): string {
	const channels = [1, 3, 5].map((index) => parseInt(hex.slice(index, index + 2), 16) || 0);
	return `#${channels
		.map((value) => clampByte(factor <= 1 ? value * factor : value + (255 - value) * (factor - 1)))
		.map((value) => value.toString(16).padStart(2, '0'))
		.join('')}`;
}
