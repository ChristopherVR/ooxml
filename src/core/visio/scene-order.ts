/**
 * Which members of a group turned in 3-D cover which (`scene-3d.ts` has the rules). Loaded on demand:
 * few drawings have such a group.
 */
import { hasBevelSize } from './bevel-3d';
import type { VisioShape } from './model';
import { faceOf, type Face } from './scene-depth';
import { apply } from './scene-3d';
import type { Projection } from './solid-3d';

/** What a member fills in its group: a box in the group's frame, `[low, high]` on each axis. */
type Extent = [x: [number, number], y: [number, number], z: [number, number]];
/** Ordering compares pairs of members; a group with more of them keeps its drawing order. */
const MAX_ORDERED = 400;
/** Each member is compared with each point of the others; past this their faces hide nothing. */
const MAX_COMPARED = 10_000_000;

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

/** The faces that the viewer sees from the front. */
function facesOf(shapes: readonly VisioShape[], { eye }: Projection, unit: number) {
	const faces = shapes.map((shape) => {
		const face = eye.z > 0 ? faceOf(shape, unit) : undefined;
		return face && eye.z > face.level ? face : undefined;
	});
	const points = faces.reduce((sum, face) => sum + (face?.points ?? 0), 0);
	return points * shapes.length > MAX_COMPARED ? [] : faces;
}
/** How far down a member reaches, with the solids in it. */
function lowestOf({ style, children }: VisioShape, unit: number, lift = 0): number {
	const { rotation3d, extrusion, bevel } = style;
	const top = lift + (rotation3d?.distance ?? 0) / unit;
	const height = hasBevelSize(bevel) ? bevel.height : 0;
	return children.reduce(
		(low, child) => Math.min(low, lowestOf(child, unit, top)),
		top - (height + (extrusion?.depth ?? 0)) / unit,
	);
}
/**
 * Whether nothing of a member is seen that is lower than `face`. What is inside the shape never is, and
 * what reaches out behind it, down to `low`, only where the viewer looks past its outline.
 */
function hides(face: Face, { box: [x, y] }: { box: Extent }, low: number, eye: Projection['eye']) {
	const share = Math.max(0, face.bottom - low) / (eye.z - low);
	const seen = (range: Extent[0], to: number): Extent[0] => [
		Math.min(range[0], range[0] + (to - range[0]) * share),
		Math.max(range[1], range[1] + (to - range[1]) * share),
	];
	return face.holds(x, y) && face.spans(seen(x, eye.x), seen(y, eye.y));
}
/** How high `face` lies if a member lies on it or in it. */
const levelUnder = ({ box: [x, y] }: { box: Extent }, face: Face | undefined) =>
	face?.holds(x, y) ? face.level : undefined;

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
	const faces = facesOf(children, scene, unit);
	/** Whether member `i` has to be drawn after member `j`; only members that meet are related. */
	const after = (i: number, j: number): boolean => {
		const [p, q] = [pictures[i]!, pictures[j]!];
		if (i === j || p[0] >= q[2] || q[0] >= p[2] || p[1] >= q[3] || q[1] >= p[3]) return false;
		const [a, b] = [extents[i]!, extents[j]!];
		if (!a.solid && !b.solid) return i > j;
		// Of one that lies in the other's face, as much shows as is higher than that.
		for (const [inner, outer] of [
			[i, j],
			[j, i],
		] as const) {
			const level = levelUnder(extents[inner]!, faces[outer]);
			if (level === undefined) continue;
			const above = extents[inner]!.box[2][1] - level;
			return Math.abs(above) < 1e-6 ? i > j : above > 0 === (inner === i);
		}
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

/**
 * The members, in the order they are drawn in, that lie on or in the face of one before them, and how
 * high that is in the frame of the group: Visio does not show what of them is lower.
 */
export function sceneFloors(
	order: readonly VisioShape[],
	scene: Projection,
	unit: number,
): ReadonlyMap<VisioShape, number> {
	const floors = new Map<VisioShape, number>();
	if (order.length < 2 || order.length > MAX_ORDERED) return floors;
	const extents = order.map((shape) => extentOf(shape, unit));
	if (!extents.some((extent) => extent.solid)) return floors;
	const faces = facesOf(order, scene, unit);
	for (const [i, shape] of order.entries()) {
		if (!extents[i]!.solid) continue;
		const low = lowestOf(shape, unit);
		const levels = faces
			.slice(0, i)
			.flatMap((face) => (face && hides(face, extents[i]!, low, scene.eye) ? face.level : []));
		if (levels.length) floors.set(shape, Math.max(...levels));
	}
	return floors;
}
