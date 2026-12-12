// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Editing one member of a drawing group (`wpg:wgp`) or drawing canvas (`wpc:wpc`) as Word does after
// a click inside the selected group: move, resize or rotate it, change its fill, outline or text, or
// delete it. Boxes here are in the group's drawn pixels; the model keeps members in the group's
// child space (`a:chOff`/`a:chExt`), mapped as `(child - chOff) * (ext / chExt)`, the rule the
// PowerPoint group code documents (`pptx/core/core/runtime/group-shape-geometry.ts`).
// `write-group-members.ts` then patches only the changed member's XML.
import type { DrawingFill, DrawingLine } from '../drawingml/index';
import type { DrawingTransform } from './drawing-arrange';
import type { GroupShapeChild, ShapeSpec } from './shape-model';

/** The size the group is drawn at, in pixels. */
export interface GroupSize {
	widthPx: number;
	heightPx: number;
}

/** A box in the group's drawn pixels, from its top-left corner. */
export interface GroupMemberBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

export interface GroupMemberChange {
	box?: GroupMemberBox;
	/** The member's rotation (degrees clockwise) and flips. */
	transform?: DrawingTransform;
	/** A fill, or null for the shape style's. Shapes only. */
	fill?: DrawingFill | null;
	/** An outline, or null for none set (the style's for a shape, no border for a picture). */
	line?: DrawingLine | null;
	/** New plain text lines; they replace the text read from the file. Shapes only. */
	text?: string[];
}

/**
 * Whether a group's members can be selected one at a time: a group or drawing canvas read from
 * the file, not turned or flipped as a whole, and not a locked canvas.
 */
export function hasEditableMembers(shape: ShapeSpec | undefined): boolean {
	return Boolean(
		shape?.groupChildren?.some((child) => child.sourceIndex !== undefined) &&
		shape.groupExtent &&
		!shape.legacyVml &&
		!shape.lockedCanvas &&
		!shape.rotation &&
		!shape.flipH &&
		!shape.flipV,
	);
}

/** Whether the member at `index` can be selected on its own. */
export function isEditableMember(shape: ShapeSpec | undefined, index: number): boolean {
	const child = shape?.groupChildren?.[index];
	return Boolean(child && child.sourceIndex !== undefined && hasEditableMembers(shape));
}

function scale(shape: ShapeSpec, { widthPx, heightPx }: GroupSize) {
	const extent = shape.groupExtent!;
	return { extent, sx: widthPx / extent.widthPx, sy: heightPx / extent.heightPx };
}

/** The member's box in the group's drawn pixels. */
export function groupMemberBox(
	shape: ShapeSpec,
	index: number,
	size: GroupSize,
): GroupMemberBox | undefined {
	const child = shape.groupChildren?.[index];
	if (!child || !shape.groupExtent) return undefined;
	const { extent, sx, sy } = scale(shape, size);
	return {
		x: (child.xPx - extent.xPx) * sx,
		y: (child.yPx - extent.yPx) * sy,
		width: child.widthPx * sx,
		height: child.heightPx * sy,
	};
}

/** The member's rotation and flips. */
export function groupMemberTransform(child: GroupShapeChild): DrawingTransform {
	const source = child.shape ?? child.picture?.transform ?? {};
	return {
		...(source.rotation ? { rotation: source.rotation } : {}),
		...(source.flipH ? { flipH: true } : {}),
		...(source.flipV ? { flipV: true } : {}),
	};
}

/** The topmost editable member under a point in the group's drawn pixels. */
export function groupMemberAt(
	shape: ShapeSpec,
	point: { x: number; y: number },
	size: GroupSize,
): number | undefined {
	const children = shape.groupChildren ?? [];
	for (let index = children.length - 1; index >= 0; index--) {
		if (!isEditableMember(shape, index)) continue;
		const box = groupMemberBox(shape, index, size)!;
		const centre = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
		// The point turned back by the member's rotation, so a turned member is hit where it shows.
		const angle = (-(groupMemberTransform(children[index]!).rotation ?? 0) * Math.PI) / 180;
		const dx = point.x - centre.x;
		const dy = point.y - centre.y;
		const x = centre.x + dx * Math.cos(angle) - dy * Math.sin(angle);
		const y = centre.y + dx * Math.sin(angle) + dy * Math.cos(angle);
		if (x >= box.x && x <= box.x + box.width && y >= box.y && y <= box.y + box.height) return index;
	}
	return undefined;
}

function changedChild(
	shape: ShapeSpec,
	child: GroupShapeChild,
	change: GroupMemberChange,
	size: GroupSize,
): GroupShapeChild {
	let next: GroupShapeChild = { ...child };
	if (change.box) {
		const { extent, sx, sy } = scale(shape, size);
		next = {
			...next,
			xPx: extent.xPx + change.box.x / sx,
			yPx: extent.yPx + change.box.y / sy,
			widthPx: Math.max(1, change.box.width / sx),
			heightPx: Math.max(1, change.box.height / sy),
		};
	}
	const turn = change.transform && {
		...(change.transform.rotation && ((change.transform.rotation % 360) + 360) % 360
			? { rotation: ((change.transform.rotation % 360) + 360) % 360 }
			: {}),
		...(change.transform.flipH ? { flipH: true } : {}),
		...(change.transform.flipV ? { flipV: true } : {}),
	};
	if (next.shape) {
		let spec: ShapeSpec = { ...next.shape };
		if (turn) {
			const { rotation: _r, flipH: _h, flipV: _v, ...rest } = spec;
			spec = { ...rest, ...turn };
		}
		if (change.fill !== undefined) {
			const { fill: _old, ...rest } = spec;
			spec = change.fill ? { ...rest, fill: change.fill } : rest;
		}
		if (change.line !== undefined) {
			const { line: _old, ...rest } = spec;
			spec = change.line ? { ...rest, line: change.line } : rest;
		}
		if (change.text) {
			const { text: _old, ...rest } = spec;
			spec = change.text.some(Boolean) ? { ...rest, text: change.text } : rest;
			const { textBoxContent: _rich, ...plain } = next;
			next = plain as GroupShapeChild;
		}
		return { ...next, shape: spec } as GroupShapeChild;
	}
	if (next.picture) {
		let picture = { ...next.picture };
		if (turn) {
			const { rotation: _r, flipH: _h, flipV: _v, ...rest } = picture.transform ?? {};
			const transform = { ...rest, ...turn };
			const { transform: _old, ...plain } = picture;
			picture = Object.keys(transform).length ? { ...plain, transform } : plain;
		}
		if (change.line !== undefined) {
			const { outline: _old, ...rest } = picture;
			picture = change.line ? { ...rest, outline: change.line } : rest;
		}
		return { ...next, picture } as GroupShapeChild;
	}
	return next;
}

/** The group `shape`, drawn at `size`, with the member at `index` changed. */
export function editGroupMember(
	shape: ShapeSpec,
	size: GroupSize,
	index: number,
	change: GroupMemberChange,
): ShapeSpec {
	if (!isEditableMember(shape, index))
		throw new Error('This member of the group cannot be edited on its own.');
	const children = [...shape.groupChildren!];
	children[index] = changedChild(shape, children[index]!, change, size);
	return { ...shape, groupChildren: children };
}

/** The group `shape` without the member at `index`; undefined when no member would remain. */
export function deleteGroupMember(shape: ShapeSpec, index: number): ShapeSpec | undefined {
	if (!isEditableMember(shape, index))
		throw new Error('This member of the group cannot be edited on its own.');
	const children = shape.groupChildren!.filter((_, at) => at !== index);
	if (!children.some((child) => child.sourceIndex !== undefined)) return undefined;
	return { ...shape, groupChildren: children };
}
