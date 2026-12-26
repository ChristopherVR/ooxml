import type { VisioPage, VisioShape } from '../model';
import type { VisioGroupShapesEdit, VisioUngroupShapeEdit } from '../edit-group-commands';
import { composeMatrix } from '../edit-connector-world';
import { visioShapePageBounds } from './diagram-parts';
import { visioStencilShape } from './formatting';
import { connectorsFromShape, hasLockedLayer, topShapeById } from './page-shape-index';
import { visioLocalRotationShape } from './shape-rotation';
import { visioNextShapeId } from './shape-id';

/** Model-level scope of Group and Ungroup: visible, unlayered, local 2D trees and 2D stencil
 * shapes, which stay instances of their master inside the group. Connectors may be glued to them.
 * Source locks, formulas and glue remain authoritative in core admission.
 */
function groupable(page: VisioPage, id: string): VisioShape | undefined {
	const shape = visioLocalRotationShape(page, id, true, true);
	if (shape) return shape.layerIds?.length ? undefined : shape;
	const stencil = visioStencilShape(page, id);
	return stencil &&
		stencil.width > 0 &&
		stencil.height > 0 &&
		!page.connectors.some((connection) => connection.fromShapeId === id)
		? stencil
		: undefined;
}

/** A connector can be grouped with the shapes its ends are glued to, or while keeping glue to a
 * top-level 2D shape outside the group; a free end stays a point. */
function groupableConnector(page: VisioPage, id: string, members: ReadonlySet<string>): boolean {
	const shape = topShapeById(page, id);
	if (
		!shape ||
		shape.kind !== 'connector' ||
		shape.hidden ||
		shape.children.length ||
		!shape.lineEnds ||
		hasLockedLayer(page, shape)
	)
		return false;
	const rows = connectorsFromShape(page, id);
	return (
		new Set(rows.map((row) => row.fromCell)).size === rows.length &&
		rows.every((row) => {
			if (row.fromCell !== 'BeginX' && row.fromCell !== 'EndX') return false;
			if (members.has(row.toShapeId)) return !!groupable(page, row.toShapeId);
			const target = topShapeById(page, row.toShapeId);
			return !!target && !target.hidden && (target.kind === 'shape' || target.kind === 'group');
		}) &&
		!page.connectors.some((row) => row.toShapeId === id)
	);
}

/** A top-level group the pointer can move as one sheet. */
export function visioMovableGroup(page: VisioPage, id: string): VisioShape | undefined {
	const shape = groupable(page, id);
	// A group dropped from a stencil is an instance, not a group that was made here.
	return shape?.kind === 'group' && !shape.masterId && shape.children.length ? shape : undefined;
}

/**
 * Whether the shapes together have non-zero extent. Collinear lines along one row or column get
 * a zero-height or zero-width group box centered at their midpoint (measured in Visio 16.0).
 */
function coverArea(shapes: readonly VisioShape[]): boolean {
	const boxes = shapes.map(visioShapePageBounds);
	const span = (low: 'minX' | 'minY', high: 'maxX' | 'maxY') =>
		Math.max(...boxes.map((box) => box[high])) - Math.min(...boxes.map((box) => box[low]));
	const dx = span('minX', 'maxX');
	const dy = span('minY', 'maxY');
	if (dx > 1e-9 && dy > 1e-9) return true;
	return shapes.every((shape) => shape.kind === 'connector') && (dx > 1e-9 || dy > 1e-9);
}

/** Group two or more selected top-level shapes; members keep page stacking order. */
export function visioGroupCommand(
	page: VisioPage,
	shapeIds: readonly string[],
): VisioGroupShapesEdit | undefined {
	if (shapeIds.length < 2 || shapeIds.length > 1000 || new Set(shapeIds).size !== shapeIds.length)
		return undefined;
	const wanted = new Set(shapeIds);
	const members = page.shapes.filter((shape) => wanted.has(shape.id));
	if (members.length !== wanted.size) return undefined;
	if (
		members.some(
			(shape) => !groupable(page, shape.id) && !groupableConnector(page, shape.id, wanted),
		)
	)
		return undefined;
	if (!coverArea(members)) return undefined;
	let shapeId: string;
	try {
		shapeId = visioNextShapeId(page);
	} catch {
		return undefined;
	}
	return {
		type: 'group-shapes',
		pageId: page.id,
		shapeId,
		memberIds: members.map((shape) => shape.id),
	};
}

/** A connector of straight runs only, which is drawn again between its ends. */
const straight = (shape: VisioShape): boolean =>
	shape.geometry.length > 0 &&
	shape.geometry.every(({ path }) => /^\s*M[\d\s,.eE+-]*L[\d\s,.eE+-]*$/.test(path));

/** A right-angle connector without a label whose runs are level or plumb on the page. */
function runsAlongPage(shape: VisioShape, group: VisioShape): boolean {
	const path = shape.geometry.length === 1 ? shape.geometry[0]!.path : '';
	if (shape.text.plainText.trim() || !/^\s*M[\d\s,.eEL+-]*$/.test(path)) return false;
	const values = path.match(/[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?/g)?.map(Number) ?? [];
	const [a, b, c, d] = composeMatrix(group.transform, shape.transform);
	for (let index = 2; index + 1 < values.length; index += 2) {
		const x = values[index]! - values[index - 2]!,
			y = values[index + 1]! - values[index - 1]!;
		if (Math.min(Math.abs(a * x + c * y), Math.abs(b * x + d * y)) > 1e-6) return false;
	}
	return true;
}

/** Ungroup exactly one selected top-level group. */
export function visioUngroupCommand(
	page: VisioPage,
	shapeIds: readonly string[],
): VisioUngroupShapeEdit | undefined {
	const id = shapeIds.length === 1 ? shapeIds[0]! : undefined;
	const group = id === undefined ? undefined : visioMovableGroup(page, id);
	if (!group || page.connectors.some((connection) => connection.toShapeId === id)) return undefined;
	// A turned or flipped group lets go of a bent connector only when its runs lie along the page.
	if (
		group.children.some(
			(member) => member.kind === 'connector' && !straight(member) && !runsAlongPage(member, group),
		) &&
		[1, 0, 0, 1].some((value, index) => Math.abs(group.transform[index]! - value) > 1e-9)
	)
		return undefined;
	return { type: 'ungroup-shape', pageId: page.id, shapeId: shapeIds[0]! };
}
