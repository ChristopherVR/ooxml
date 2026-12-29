/**
 * Which members of a group turned in 3-D cover which (`scene-3d.ts` has the rules). Loaded on demand:
 * few drawings have such a group.
 */
import type { VisioGeometry, VisioShape, VisioStyle } from './model';
import { apply } from './scene-3d';
import type { Projection } from './solid-3d';

/** What a member fills in its group: a box in the group's frame, `[low, high]` on each axis. */
type Extent = [x: [number, number], y: [number, number], z: [number, number]];
/** Ordering compares pairs of members; a group with more of them keeps its drawing order. */
const MAX_ORDERED = 400;

/** Which paint sets a path's outer edge, if the path contributes to the scene. */
export function scenePathPaint(part: VisioGeometry, style: VisioStyle) {
	if (part.stroke && style.linePattern !== 0) return 'stroke';
	return part.fill && style.fill !== 'none' ? 'fill' : undefined;
}

function extentOf(shape: VisioShape, unit: number, lift = 0): { box: Extent; solid: boolean } {
	const { rotation3d, extrusion, bevel } = shape.style;
	const top = lift + (rotation3d?.distance ?? 0) / unit;
	const corners = [0, shape.width].flatMap((x) =>
		[0, shape.height].map((y) => apply(shape.transform, x, y)),
	);
	const range = (values: number[]): [number, number] => [Math.min(...values), Math.max(...values)];
	const z: [number, number] = [top - (extrusion?.depth ?? 0) / unit, top];
	// A picture can show a bevel yet keep drawing order when its frame has no fill or line.
	// A painted frame or the other member's solid still decides depth (scene-order-native.md).
	let solid =
		!!bevel && !shape.hidden && shape.geometry.some((part) => scenePathPaint(part, shape.style));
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
	/** Why member `i` comes after member `j`. Only members that meet are related. */
	const after = (i: number, j: number): 'depth' | 'order' | undefined => {
		const [p, q] = [pictures[i]!, pictures[j]!];
		if (i === j || p[0] >= q[2] || q[0] >= p[2] || p[1] >= q[3] || q[1] >= p[3]) return;
		const [a, b] = [extents[i]!, extents[j]!];
		if (a.solid || b.solid) {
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
	const result: VisioShape[] = [];
	while (left.size) {
		// In a cycle give depth precedence over drawing order. If depth itself cycles, use the first.
		const remaining = [...left];
		const next =
			remaining.find((i) => !waiting[i]) ?? remaining.find((i) => !depth[i]) ?? remaining[0]!;
		left.delete(next);
		result.push(children[next]!);
		for (const i of left) {
			const reason = over[i]![next];
			if (reason) waiting[i]!--;
			if (reason === 'depth') depth[i]!--;
		}
	}
	return result;
}
