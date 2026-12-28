/**
 * Groups turned by 3-D Rotation, DOM-free.
 *
 * Visio 16 draws a turned group as one scene, measured on its raster export: every member is
 * projected about the group's centre with the group's camera, and a member's own rotation (or that
 * of a group inside it) is ignored. `Perspective` on the group is enough to make it a scene.
 * `DistanceFromGround` lifts a shape towards the viewer before the turn, and a group's distance
 * adds to that of its members. Depth is not inherited: only a member with its own bevel is solid.
 * A solid covers and is covered by what lies farther and nearer, whatever the drawing order; flat
 * members keep theirs, and so does a solid whose front lies in the plane of a flat one.
 *
 * A flip is no part of the turn: Visio mirrors the flat shape top to bottom, turns that in 3-D, and
 * then turns the picture by its `Angle`, with half a turn more for `FlipX`. The lamps of a turned
 * shape or group stay where they are on the page, while those of a flat shape go with it.
 */
import type { VisioMatrix, VisioShape } from './model';
import { isLitSolid, visioRotation3dMatrix } from './bevel-3d';
import { createProjection, type Point2, type Projection } from './solid-3d';

const apply = (m: VisioMatrix, x: number, y: number) => ({
	x: m[0] * x + m[2] * y + m[4],
	y: m[1] * x + m[3] * y + m[5],
});
/** The projection as seen from the frame of a member placed by `m` and lifted by `lift`. */
export function placedProjection(scene: Projection, m: VisioMatrix, lift = 0): Projection {
	const det = m[0] * m[3] - m[1] * m[2];
	if (!Number.isFinite(1 / det)) return scene;
	const back = (p: { x: number; y: number }) => {
		const [x, y] = [p.x - m[4], p.y - m[5]];
		return { x: (m[3] * x - m[2] * y) / det, y: (m[0] * y - m[1] * x) / det };
	};
	return {
		point(x, y, z = 0) {
			const p = apply(m, x, y);
			return back(scene.point(p.x, p.y, z + lift));
		},
		depth(x, y, z = 0) {
			const p = apply(m, x, y);
			return scene.depth(p.x, p.y, z + lift);
		},
		scale(x, y, z = 0) {
			const p = apply(m, x, y);
			return scene.scale(p.x, p.y, z + lift);
		},
		eye: { ...back(scene.eye), z: scene.eye.z - lift },
		perspective: scene.perspective,
	};
}

/** What a member fills in its group: a box in the group's frame, `[low, high]` on each axis. */
type Extent = [x: [number, number], y: [number, number], z: [number, number]];
/** Ordering compares pairs of members; a group with more of them keeps its drawing order. */
const MAX_ORDERED = 400;

function extentOf(shape: VisioShape, unit: number, lift = 0): { box: Extent; solid: boolean } {
	const { rotation3d, extrusion, bevel } = shape.style;
	const top = lift + (rotation3d?.distance ?? 0) / unit;
	const corners = [0, shape.width].flatMap((x) =>
		[0, shape.height].map((y) => apply(shape.transform, x, y)),
	);
	const range = (values: number[]): [number, number] => [Math.min(...values), Math.max(...values)];
	const z: [number, number] = [top - (extrusion?.depth ?? 0) / unit, top];
	// Without geometry to show there is nothing solid to see.
	let solid = !!bevel && !shape.hidden && shape.geometry.length > 0;
	for (const child of shape.children) {
		const inner = extentOf(child, unit, top);
		z[0] = Math.min(z[0], inner.box[2][0]);
		z[1] = Math.max(z[1], inner.box[2][1]);
		solid ||= inner.solid;
	}
	return { box: [range(corners.map((p) => p.x)), range(corners.map((p) => p.y)), z], solid };
}

/** Whether `a` can cover `b` for a viewer at `eye`: a plane between them has `a` on its side. */
function covers(a: Extent, b: Extent, eye: readonly number[]): boolean {
	for (const axis of [2, 0, 1] as const) {
		const [[aLow, aHigh], [bLow, bHigh]] = [a[axis], b[axis]];
		// Fronts in one plane, such as a solid on a flat card: depth does not decide.
		if (axis === 2 && eye[2]! > 0 && Math.abs(aHigh - bHigh) < 1e-6) continue;
		const flat = aLow === bLow && aHigh === bHigh;
		if (!flat && aLow >= bHigh - 1e-6) return eye[axis]! > aLow;
		if (!flat && bLow >= aHigh - 1e-6) return eye[axis]! < bLow;
	}
	// They run into each other: the one that reaches further out mostly shows.
	return eye[2]! > 0 ? a[2][1] > b[2][1] + 1e-6 : a[2][0] < b[2][0] - 1e-6;
}

/** The rectangle a box takes in the picture: `[left, bottom, right, top]`. */
function pictureOf([x, y, z]: Extent, scene: Projection): [number, number, number, number] {
	const points = x.flatMap((px) => y.flatMap((py) => z.map((pz) => scene.point(px, py, pz))));
	const [xs, ys] = [points.map((p) => p.x), points.map((p) => p.y)];
	return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

/** A turned group's members from far to near; `unit` is how many inches one local unit measures. */
export function sceneOrder(
	children: readonly VisioShape[],
	scene: Projection,
	unit: number,
): readonly VisioShape[] {
	const count = children.length;
	if (count < 2 || count > MAX_ORDERED) return children;
	const extents = children.map((child) => extentOf(child, unit));
	if (!extents.some((extent) => extent.solid)) return children;
	const eye = [scene.eye.x, scene.eye.y, scene.eye.z];
	const pictures = extents.map(({ box }) => pictureOf(box, scene));
	/** Whether member `i` has to be drawn after member `j`; only members that meet are related. */
	const after = (i: number, j: number): boolean => {
		const [p, q] = [pictures[i]!, pictures[j]!];
		if (i === j || p[0] >= q[2] || q[0] >= p[2] || p[1] >= q[3] || q[1] >= p[3]) return false;
		const [a, b] = [extents[i]!, extents[j]!];
		if (!a.solid && !b.solid) return i > j;
		return covers(a.box, b.box, eye) && !covers(b.box, a.box, eye);
	};
	const over = extents.map((_, i) => extents.map((_other, j) => after(i, j)));
	const waiting = over.map((row) => row.filter(Boolean).length);
	const left = new Set(children.keys());
	const result: VisioShape[] = [];
	while (left.size) {
		// Shapes that cover each other in a circle fall back to the drawing order.
		const next = [...left].find((i) => !waiting[i]) ?? [...left][0]!;
		left.delete(next);
		result.push(children[next]!);
		for (const i of left) if (over[i]![next]) waiting[i]!--;
	}
	return result;
}

/** The rotation of a shape as it is in its own frame, which `world` can mirror. */
function turnOf(shape: VisioShape, world: VisioMatrix) {
	const turn = shape.style.rotation3d!;
	const mirrored = world[0] * world[3] < world[1] * world[2];
	return mirrored ? { ...turn, y: -turn.y, z: -turn.z } : turn;
}
/** The rotation about the shape's centre as a matrix over its local y-up coordinates. */
export function turnMatrix(shape: VisioShape, world: VisioMatrix): VisioMatrix {
	const [a, b, c, d] = visioRotation3dMatrix(turnOf(shape, world));
	const [cx, cy] = [shape.width / 2, shape.height / 2];
	return [a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy];
}

/** A shape drawn through the point-by-point projection (perspective and/or extrusion). */
export interface SolidRender {
	projection: Projection;
	/** Turns a direction in the shape into one in the light: `[a, b, c, d]` of a matrix. */
	lamps: Lamps;
	/** Inches per local unit, so a depth in inches becomes local units. */
	unit: number;
	/** Where the projected shape, its extrusion and its contour can reach, in local units. */
	bounds: { x: number; y: number; width: number; height: number };
	/** Drawn as the member of a turned group, whose rotation replaces the shape's own. */
	member: boolean;
}
export type Lamps = readonly [a: number, b: number, c: number, d: number];
/** How a matrix turns and mirrors, without its size. */
function lampsOf([a, b, c, d]: VisioMatrix): Lamps {
	const long = Math.hypot(a, b) || 1;
	const [x, y] = [a / long, b / long];
	return a * d < b * c ? [x, y, y, -x] : [x, y, -y, x];
}
const joinLamps = ([a, b, c, d]: Lamps, [e, f, g, h]: Lamps): Lamps => [
	a * e + c * f,
	b * e + d * f,
	a * g + c * h,
	b * g + d * h,
];
/** A group turned in 3-D, as seen from the frame of the shapes directly in it. */
export interface Scene {
	projection: Projection;
	lamps: Lamps;
	unit: number;
}

/** Inches to a unit of a shape placed by `world`. */
export const inchesPerUnit = (world: VisioMatrix) =>
	Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;

export const isTurned = ({ style: { rotation3d } }: VisioShape): boolean =>
	!!rotation3d && (rotation3d.x !== 0 || rotation3d.y !== 0 || rotation3d.z !== 0);
/** Whether a group makes its members one 3-D scene, unless it is in one itself. */
export const startsScene = (shape: VisioShape): boolean =>
	shape.kind === 'group' && (isTurned(shape) || !!shape.style.rotation3d?.perspective);
const liftOf = (shape: VisioShape, unit: number) => (shape.style.rotation3d?.distance ?? 0) / unit;

/** The shape's own camera, turning about its centre, with the shape lifted from the ground. */
function ownProjection(shape: VisioShape, unit: number, world: VisioMatrix): Projection {
	const projection = createProjection(
		turnOf(shape, world),
		{ x: shape.width / 2, y: shape.height / 2 },
		unit,
	);
	return placedProjection(projection, [1, 0, 0, 1, 0, 0], liftOf(shape, unit));
}
/** The scene the members of `shape` are in: the one it is in itself, or the one it starts. */
export function childScene(
	shape: VisioShape,
	world: VisioMatrix,
	scene: Scene | undefined,
): Scene | undefined {
	if (shape.kind !== 'group') return undefined;
	const unit = scene?.unit ?? inchesPerUnit(world);
	if (scene)
		return {
			unit,
			lamps: joinLamps(scene.lamps, lampsOf(shape.transform)),
			projection: placedProjection(scene.projection, shape.transform, liftOf(shape, unit)),
		};
	if (!startsScene(shape)) return undefined;
	return { unit, lamps: lampsOf(world), projection: ownProjection(shape, unit, world) };
}
/** How a turned group flattens its own plane, as a matrix; with a perspective, as near its centre. */
export function planeMatrix(
	{ width, height }: Pick<VisioShape, 'width' | 'height'>,
	{ projection }: Pick<Scene, 'projection'>,
): VisioMatrix {
	const [x, y, step] = [width / 2, height / 2, 1e-3];
	const at = projection.point(x, y);
	const right = projection.point(x + step, y);
	const up = projection.point(x, y + step);
	const [a, b] = [(right.x - at.x) / step, (right.y - at.y) / step];
	const [c, d] = [(up.x - at.x) / step, (up.y - at.y) / step];
	return [a, b, c, d, at.x - a * x - c * y, at.y - b * x - d * y];
}
/** The order to draw a group's members in: as saved, or far to near among solids in a scene. */
export const drawingOrder = (shape: VisioShape, scene: Scene | undefined): readonly VisioShape[] =>
	scene ? sceneOrder(shape.children, scene.projection, scene.unit) : shape.children;

/**
 * Perspective cannot be expressed as an SVG matrix, and a solid needs the projected outline, so a
 * shape with either, one lifted from the ground and every member of a turned group is drawn
 * from projected polylines (curves flattened). Without them the 3-D rotation stays a matrix on a
 * wrapper group (`rotation3dWrapper`).
 */
export function solidRender(
	shape: VisioShape,
	world: VisioMatrix,
	scene?: Scene,
): SolidRender | undefined {
	const { rotation3d: rotation, extrusion } = shape.style;
	const turned = isTurned(shape);
	if (
		!scene &&
		!(rotation?.perspective
			? turned || rotation.distance || isLitSolid(shape.style)
			: turned && (isLitSolid(shape.style) || rotation?.distance))
	)
		return undefined;
	const unit = scene?.unit ?? inchesPerUnit(world);
	const projection = scene
		? placedProjection(scene.projection, shape.transform, liftOf(shape, unit))
		: ownProjection(shape, unit, world);
	const depth = (extrusion?.depth ?? 0) / unit;
	const height = (shape.style.bevel?.height ?? 0) / unit;
	const margin = ((shape.style.contour?.size ?? 0) + shape.style.lineWidth) / unit;
	const corners: Point2[] = [];
	for (const z of depth + height > 0 ? [0, -height - depth] : [0])
		for (const x of [0, shape.width])
			for (const y of [0, shape.height]) corners.push(projection.point(x, y, z));
	const xs = corners.map((p) => p.x);
	const ys = corners.map((p) => p.y);
	const [x, y] = [Math.min(...xs) - margin, Math.min(...ys) - margin];
	return {
		projection,
		lamps: scene ? joinLamps(scene.lamps, lampsOf(shape.transform)) : lampsOf(world),
		unit,
		member: !!scene,
		bounds: { x, y, width: Math.max(...xs) + margin - x, height: Math.max(...ys) + margin - y },
	};
}
