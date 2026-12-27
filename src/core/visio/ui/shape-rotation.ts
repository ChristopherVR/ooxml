import type { VisioEdit } from '../edit';
import { connectionPointIndex, followsGroupTransform } from '../edit-connector-glue';
import type { VisioPage, VisioShape } from '../model';
import { visioShows } from '../visibility';
import { visioStencilInstanceShape } from './formatting';
import { connectorsFromShape, hasLockedLayer, topShapeById } from './page-shape-index';
/**
 * The model-level scope of local rotation: a shape or group drawn here. A group may hold 2D
 * stencil shapes; each stays an instance of its master and moves with the group as one member.
 * Source protections remain enforced by core edits.
 */
export function visioLocalRotationShape(
	page: VisioPage,
	shapeId: string,
	includeGroups = true,
	/** Connectors glued to the group or its members follow it (core lays them out again). */
	followGlue = false,
): VisioShape | undefined {
	const shape = topShapeById(page, shapeId);
	if (!shape || !visioShows(shape)) return undefined;
	const pending = [shape],
		ids = new Set<string>(),
		internal = new Set<string>();
	while (pending.length) {
		const node = pending.pop()!;
		if (node !== shape && node.masterId) {
			if (!['shape', 'group'].includes(node.kind) || !(node.width > 0 && node.height > 0))
				return undefined;
			const inner = [node];
			while (inner.length) {
				const item = inner.pop()!;
				if (ids.size >= 10000 || ids.has(item.id)) return undefined;
				ids.add(item.id);
				inner.push(...item.children);
			}
			continue;
		}
		const validSize =
			node.kind === 'group' && node.children.every((child) => child.kind === 'connector')
				? node.width >= 0 && node.height >= 0 && (node.width > 0 || node.height > 0)
				: node.width > 0 && node.height > 0;
		if (
			ids.size >= 10000 ||
			ids.has(node.id) ||
			node.masterId ||
			!node.rotation ||
			!validSize ||
			![...node.transform, node.rotation.pinX, node.rotation.pinY, node.rotation.angle].every(
				Number.isFinite,
			) ||
			(node.kind === 'group'
				? !includeGroups || !node.children.length
				: node.kind !== 'shape' || !!node.children.length)
		)
			return undefined;
		ids.add(node.id);
		let siblings: Set<string> | undefined;
		for (const child of node.children) {
			if (followGlue && child.kind === 'connector' && !child.children.length && child.lineEnds) {
				const rows = connectorsFromShape(page, child.id);
				siblings ??= new Set(
					node.children.filter((item) => item.kind === 'shape').map((item) => item.id),
				);
				if (
					ids.has(child.id) ||
					ids.size >= 10000 ||
					hasLockedLayer(page, child) ||
					new Set(rows.map((row) => row.fromCell)).size !== rows.length ||
					rows.some((row) => {
						if (row.fromCell !== 'BeginX' && row.fromCell !== 'EndX') return true;
						if (siblings!.has(row.toShapeId)) return false;
						if (row.toShapeId === shapeId || ids.has(row.toShapeId)) return true;
						const target = topShapeById(page, row.toShapeId);
						return (
							!target || !visioShows(target) || (target.kind !== 'shape' && target.kind !== 'group')
						);
					})
				)
					return undefined;
				ids.add(child.id);
				internal.add(child.id);
			} else pending.push(child);
		}
	}
	for (const connection of page.connectors) {
		if (internal.has(connection.toShapeId)) return undefined;
		if (internal.has(connection.fromShapeId)) continue;
		if (ids.has(connection.fromShapeId)) return undefined;
		if (shape.kind !== 'group' || !ids.has(connection.toShapeId)) continue;
		const point = connectionPointIndex(connection.toCell);
		if (
			connection.toShapeId === shapeId &&
			point !== undefined &&
			!shape.connectionPoints?.some((item) => item.index === point)
		)
			return undefined;
		if (
			!followGlue ||
			!followsGroupTransform(
				connection.fromCell,
				connection.toCell,
				connection.toShapeId === shapeId,
			)
		)
			return undefined;
	}
	return shape;
}
/**
 * What Rotate and Flip act on: a local shape or group, or a stencil instance (a group included), whose
 * angle and flip flags are saved as local values over its master.
 */
export function visioRotationShape(
	page: VisioPage,
	shapeId: string,
	includeGroups = true,
): VisioShape | undefined {
	const local = visioLocalRotationShape(page, shapeId, includeGroups, true);
	if (local) return local;
	const shape = visioStencilInstanceShape(page, shapeId);
	if (
		!shape?.rotation ||
		!(shape.width > 0 && shape.height > 0) ||
		![...shape.transform, shape.rotation.pinX, shape.rotation.pinY, shape.rotation.angle].every(
			Number.isFinite,
		) ||
		page.connectors.some((connection) => connection.fromShapeId === shapeId)
	)
		return undefined;
	return shape;
}
/** Native per-shape quarter turns normalize to signed angles while retaining the saved pin. */
export function visioQuarterTurnCommand(
	page: VisioPage,
	shapeId: string,
	direction: 'left' | 'right',
): Extract<VisioEdit, { type: 'rotate-shape' }> | undefined {
	const shape = visioRotationShape(page, shapeId);
	if (!shape?.rotation || !Number.isFinite(shape.rotation.angle)) return undefined;
	const angle = shape.rotation.angle + ((direction === 'left' ? 1 : -1) * Math.PI) / 2;
	let normalized = Math.atan2(Math.sin(angle), Math.cos(angle));
	// Native XML rounds angle caches; keep the signed half-turn rather than crossing the branch cut.
	if (Math.abs(Math.abs(normalized) - Math.PI) < 1e-12) normalized = Math.sign(angle) * Math.PI;
	return {
		type: 'rotate-shape',
		pageId: page.id,
		shapeId,
		angle: normalized,
	};
}
