/**
 * Which members of a group turned in 3-D cover which (`scene-3d.ts` has the rules). Loaded on demand:
 * few drawings have such a group.
 */
import { hasBevelSize } from './bevel-3d';
import type { VisioGeometry, VisioShape, VisioStyle } from './model';
import { faceOf, type Face } from './scene-depth';
import { apply } from './scene-3d';
import type { Projection } from './solid-3d';

/** What a member fills in its group: a box in the group's frame, `[low, high]` on each axis. */
type Extent = [x: [number, number], y: [number, number], z: [number, number]];
/** Ordering compares pairs of members; a group with more of them keeps its drawing order. */
const MAX_ORDERED = 400;
/** Each member is compared with each point of the others; past this their faces hide nothing. */
const MAX_COMPARED = 10_000_000;

/** Which paint sets a path's outer edge, if the path contributes to the scene. */
export function scenePathPaint(part: VisioGeometry, style: VisioStyle) {
	if (part.stroke && style.linePattern !== 0) return 'stroke';
	return part.fill && style.fill !== 'none' ? 'fill' : undefined;
}

interface Member {
	box: Extent;
	shown: boolean;
	solid: boolean;
	/** How far down the member reaches, including bevels and the solids in it. */
	low: number;
}
function extentOf(
	shape: VisioShape,
	unit: number,
	visible?: WeakMap<VisioShape, boolean>,
	lift = 0,
): Member {
	const { rotation3d, extrusion, bevel } = shape.style;
	const top = lift + (rotation3d?.distance ?? 0) / unit;
	const corners = [0, shape.width].flatMap((x) =>
		[0, shape.height].map((y) => apply(shape.transform, x, y)),
	);
	const range = (values: number[]): [number, number] => [Math.min(...values), Math.max(...values)];
	const z: [number, number] = [top - (extrusion?.depth ?? 0) / unit, top];
	const shown =
		(visible?.get(shape) ?? !shape.hidden) &&
		!(shape.kind === 'group' && shape.groupDisplayMode === 0);
	// A picture can show a bevel yet keep drawing order when its frame has no fill or line.
	// A painted frame or the other member's solid still decides depth (scene-order-native.md).
	let solid = !!bevel && shown && shape.geometry.some((part) => scenePathPaint(part, shape.style));
	let low = z[0] - (hasBevelSize(bevel) ? bevel.height / unit : 0);
	for (const child of shape.children) {
		const inner = extentOf(child, unit, visible, top);
		z[0] = Math.min(z[0], inner.box[2][0]);
		z[1] = Math.max(z[1], inner.box[2][1]);
		low = Math.min(low, inner.low);
		solid ||= inner.solid;
	}
	return {
		box: [range(corners.map((p) => p.x)), range(corners.map((p) => p.y)), z],
		shown,
		solid,
		low,
	};
}

/** The faces that the viewer sees from the front. */
function facesOf(
	shapes: readonly VisioShape[],
	extents: Member[],
	{ eye }: Projection,
	unit: number,
) {
	const faces: (Face | undefined)[] = [];
	if (eye.z <= 0) return faces;
	let points = 0;
	for (const [i, shape] of shapes.entries()) {
		const face = extents[i]!.shown ? faceOf(shape, unit) : undefined;
		points += face?.points ?? 0;
		if (points * shapes.length > MAX_COMPARED) return [];
		faces.push(face && eye.z > face.level ? face : undefined);
	}
	return faces;
}
/**
 * Whether nothing of a member is seen that is lower than `face`. What is inside the shape never is, and
 * what reaches out behind it, down to `low`, only where the viewer looks past its outline.
 */
function hides(face: Face, { box: [x, y], low }: Member, eye: Projection['eye']) {
	if (!face.holds(x, y)) return false;
	if (low >= face.bottom) return true;
	const share = (face.bottom - low) / (eye.z - low);
	const seen = (range: Extent[0], to: number): Extent[0] => [
		Math.min(range[0], range[0] + (to - range[0]) * share),
		Math.max(range[1], range[1] + (to - range[1]) * share),
	];
	return face.spans(seen(x, eye.x), seen(y, eye.y));
}
/** How high `face` lies if a member lies on it or in it. */
const levelUnder = ({ box: [x, y] }: Member, face: Face | undefined) =>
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
	return sceneMembers(children, scene, unit).order;
}

/** Order members and clip them against the same visible faces, flattening each outline once. */
export function sceneMembers(
	children: readonly VisioShape[],
	scene: Projection,
	unit: number,
	visible?: WeakMap<VisioShape, boolean>,
) {
	const floors = new Map<VisioShape, number>();
	const behind = new Map<VisioShape, { shape: VisioShape; level: number }>();
	const count = children.length;
	if (count < 2 || count > MAX_ORDERED) return { order: children, floors, behind };
	const extents = children.map((child) => extentOf(child, unit, visible));
	if (!extents.some((extent) => extent.solid)) return { order: children, floors, behind };
	const eye = [scene.eye.x, scene.eye.y, scene.eye.z];
	const pictures = extents.map(({ box }) => pictureOf(box, scene));
	const faces = facesOf(children, extents, scene, unit);
	/** Why member `i` comes after member `j`. Only members that meet are related. */
	const after = (i: number, j: number): 'depth' | 'order' | undefined => {
		const [p, q] = [pictures[i]!, pictures[j]!];
		if (i === j || p[0] >= q[2] || q[0] >= p[2] || p[1] >= q[3] || q[1] >= p[3]) return;
		const [a, b] = [extents[i]!, extents[j]!];
		if (a.solid || b.solid) {
			// Where a face encloses the other member, compare against the height of that face.
			for (const [inner, outer] of [
				[i, j],
				[j, i],
			] as const) {
				const level = levelUnder(extents[inner]!, faces[outer]);
				if (level === undefined) continue;
				const height = extents[inner]!.box[2][1] - level;
				if (Math.abs(height) < 1e-6) return i > j ? 'order' : undefined;
				return height > 0 === (inner === i) ? 'depth' : undefined;
			}
			const above = covers(a.box, b.box, eye);
			const below = covers(b.box, a.box, eye);
			if (above !== below) return above ? 'depth' : undefined;
		}
		// A tie still needs an edge. Otherwise a third member can delay a board until after
		// the shapes on its face, hiding them even though the fronts are in the same plane.
		return i > j ? 'order' : undefined;
	};
	const over = extents.map((_, i) => extents.map((_other, j) => after(i, j)));
	const waiting = over.map((row) => row.filter(Boolean).length);
	const depth = over.map((row) => row.filter((reason) => reason === 'depth').length);
	const left = new Set(children.keys());
	const order: VisioShape[] = [];
	const earlier: Face[] = [];
	let panel: { shape: VisioShape; face: Face } | undefined;
	while (left.size) {
		// In a cycle give depth precedence over drawing order. If depth itself cycles, use the first.
		const remaining = [...left];
		const next =
			remaining.find((i) => !waiting[i]) ?? remaining.find((i) => !depth[i]) ?? remaining[0]!;
		left.delete(next);
		const shape = children[next]!;
		const member = extents[next]!;
		const face = faces[next];
		order.push(shape);
		// A solid can only be clipped by a face that has already been drawn.
		if (member.solid) {
			let floor = -Infinity;
			for (const face of earlier)
				if (face.level > floor && hides(face, member, scene.eye)) floor = face.level;
			if (floor > -Infinity) floors.set(shape, floor);
			// For neighbouring layers the insert can straddle a translucent panel without
			// changing the order of any other shape. Only an opaque insert can cover its own back.
			else if (
				panel &&
				face &&
				!face.translucent &&
				!shape.image &&
				!shape.style.linePattern &&
				hasBevelSize(shape.style.bevel) &&
				member.low < panel.face.level &&
				hides(panel.face, member, scene.eye)
			)
				behind.set(panel.shape, { shape, level: panel.face.level });
		}
		if (face && !face.translucent) earlier.push(face);
		// A hidden leaf puts no paint between the panel and the insert.
		if (member.shown || shape.children.length)
			panel = face?.translucent && !shape.image && !floors.has(shape) ? { shape, face } : undefined;
		for (const i of left) {
			const reason = over[i]![next];
			if (reason) waiting[i]!--;
			if (reason === 'depth') depth[i]!--;
		}
	}
	return { order, floors, behind };
}
