import type { VisioPage, VisioShape } from '../model';
import type { VisioGroupShapesEdit, VisioUngroupShapeEdit } from '../edit-group-commands';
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

/** A connector can be grouped with both of the shapes its ends are glued to. */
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
		rows.length === 2 &&
		['BeginX', 'EndX'].every((cell) =>
			rows.some(
				(row) =>
					row.fromCell === cell && members.has(row.toShapeId) && !!groupable(page, row.toShapeId),
			),
		) &&
		!page.connectors.some((row) => row.toShapeId === id)
	);
}

/** A top-level group the pointer can move as one sheet. */
export function visioMovableGroup(page: VisioPage, id: string): VisioShape | undefined {
	const shape = groupable(page, id);
	// A group dropped from a stencil is an instance, not a group that was made here.
	return shape?.kind === 'group' && !shape.masterId && shape.children.length ? shape : undefined;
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
	if (members.length !== wanted.size || members.every((shape) => shape.kind === 'connector'))
		return undefined;
	if (
		members.some(
			(shape) => !groupable(page, shape.id) && !groupableConnector(page, shape.id, wanted),
		)
	)
		return undefined;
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

/** A connector of one straight run, which is drawn again between its shapes. */
const straight = (shape: VisioShape): boolean =>
	shape.geometry.length === 1 && /^\s*M[\d\s,.eE+-]*L[\d\s,.eE+-]*$/.test(shape.geometry[0]!.path);

/** Ungroup exactly one selected top-level group. */
export function visioUngroupCommand(
	page: VisioPage,
	shapeIds: readonly string[],
): VisioUngroupShapeEdit | undefined {
	const id = shapeIds.length === 1 ? shapeIds[0]! : undefined;
	const group = id === undefined ? undefined : visioMovableGroup(page, id);
	if (!group || page.connectors.some((connection) => connection.toShapeId === id)) return undefined;
	// A turned or flipped group cannot let go of what keeps its own pose formulas, nor of bends.
	if (
		group.children.some((member) =>
			member.kind === 'connector' ? !straight(member) : member.masterId,
		) &&
		[1, 0, 0, 1].some((value, index) => Math.abs(group.transform[index]! - value) > 1e-9)
	)
		return undefined;
	return { type: 'ungroup-shape', pageId: page.id, shapeId: shapeIds[0]! };
}
