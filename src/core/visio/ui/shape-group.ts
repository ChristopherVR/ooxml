import type { VisioPage, VisioShape } from '../model';
import type { VisioGroupShapesEdit, VisioUngroupShapeEdit } from '../edit-group-commands';
import { visioShows } from '../visibility';
import { visioShapePageBounds } from './diagram-parts';
import { visioStencilShape } from './formatting';
import {
	connectorsFromShape,
	hasLockedLayer,
	subShapeEntry,
	topShapeById,
} from './page-shape-index';
import { visioLocalRotationShape } from './shape-rotation';
import { visioNextShapeId } from './shape-id';

/** Model-level scope of Group and Ungroup: local 2D trees and 2D stencil shapes of which
 * something shows, off locked layers. Stencil shapes stay instances of their master inside the group. Connectors may be glued to them.
 * Source locks, formulas and glue remain authoritative in core admission.
 */
function groupable(page: VisioPage, id: string): VisioShape | undefined {
	const shape = visioLocalRotationShape(page, id, true, true);
	if (shape) return hasLockedLayer(page, shape) ? undefined : shape;
	const stencil = visioStencilShape(page, id);
	return stencil &&
		stencil.width > 0 &&
		stencil.height > 0 &&
		!page.connectors.some((connection) => connection.fromShapeId === id)
		? stencil
		: undefined;
}

const holdsShape = (shape: VisioShape, id: string): boolean =>
	shape.id === id || shape.children.some((child) => holdsShape(child, id));

/** A connector can be grouped with the shapes its ends are glued to, or while keeping glue to a
 * 2D shape outside the group or in another one; a free end stays a point. */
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
			// Glue to a member of another group is kept too.
			const target = topShapeById(page, row.toShapeId) ?? subShapeEntry(page, row.toShapeId)?.top;
			return !!target && visioShows(target) && (target.kind === 'shape' || target.kind === 'group');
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

/** Ungroup exactly one selected top-level group. */
export function visioUngroupCommand(
	page: VisioPage,
	shapeIds: readonly string[],
): VisioUngroupShapeEdit | undefined {
	const id = shapeIds.length === 1 ? shapeIds[0]! : undefined;
	const group = id === undefined ? undefined : visioMovableGroup(page, id);
	if (!group) return undefined;
	return { type: 'ungroup-shape', pageId: page.id, shapeId: shapeIds[0]! };
}
