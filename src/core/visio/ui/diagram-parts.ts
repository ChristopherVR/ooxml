import type { VisioPage, VisioShape } from '../model';
import type { VisioEdit } from '../edit-commands';
import {
	VISIO_LIST_SPACING,
	VISIO_CONTAINER_HEADING,
	VISIO_CONTAINER_MARGIN,
} from '../edit-diagram-parts-commands';
import { listPosition } from '../container-relationships';
import { visioShows } from '../visibility';
import { visioPageEditToDrawing } from './page-edit';
import type {
	VisioCalloutStyle,
	VisioContainerStyle,
	VisioInsertCalloutEdit,
	VisioInsertContainerEdit,
	VisioReconcileContainersEdit,
	VisioPartBox,
} from '../edit-diagram-parts-commands';
import { visioNextShapeId } from './shape-id';

/** Size of a new empty container and of a new callout, in page inches. */
const EMPTY_CONTAINER = { width: 3, height: 2 };
const CALLOUT = { width: 1.5, height: 0.6 };
/** How far a new callout sits above and to the right of its target, in page inches. */
const CALLOUT_OFFSET = 0.5;

const topLevel = (page: VisioPage, id: string) => page.shapes.find((shape) => shape.id === id);
/** The page-space (y-up) bounds of a top-level shape's alignment box. */
export function visioShapePageBounds(shape: VisioShape) {
	const [a, b, c, d, e, f] = shape.transform;
	const xs: number[] = [],
		ys: number[] = [];
	for (const [x, y] of [
		[0, 0],
		[shape.width, 0],
		[0, shape.height],
		[shape.width, shape.height],
	] as const) {
		xs.push(a * x + c * y + e);
		ys.push(b * x + d * y + f);
	}
	return {
		minX: Math.min(...xs),
		maxX: Math.max(...xs),
		minY: Math.min(...ys),
		maxY: Math.max(...ys),
	};
}
/** A page-inch box in the edit API's drawing inches. */
function drawingBox(page: VisioPage, box: VisioPartBox): VisioPartBox {
	const ratio = page.drawingToPageScale ?? 1;
	if (!Number.isFinite(ratio) || ratio <= 0) throw new Error('Invalid page scale.');
	return {
		x: box.x / ratio,
		y: box.y / ratio,
		width: box.width / ratio,
		height: box.height / ratio,
	};
}
const clamp = (value: number, low: number, high: number) =>
	Math.min(Math.max(value, low), Math.max(low, high));

/**
 * Insert > Container around the selected top-level shapes, or an empty one at the page centre
 * when nothing is selected. Source admission (members, IDs) stays authoritative in core.
 */
export function visioContainerCommand(
	page: VisioPage,
	shapeIds: readonly string[],
	style: VisioContainerStyle,
	heading = 'Container',
): VisioInsertContainerEdit | undefined {
	if (shapeIds.length > 1000 || new Set(shapeIds).size !== shapeIds.length) return undefined;
	const members = shapeIds.map((id) => topLevel(page, id));
	if (members.some((shape) => !shape || !visioShows(shape))) return undefined;
	const list = style === 'vertical-list' || style === 'horizontal-list';
	if (
		list &&
		members.some(
			(shape) =>
				!shape?.rotation || shape.kind !== 'shape' || shape.structure || shape.children.length,
		)
	)
		return undefined;
	let shapeId: string;
	try {
		shapeId = visioNextShapeId(page);
	} catch {
		return undefined;
	}
	// A list follows its reading direction. Other containers keep the page's stacking order.
	const order = new Map(
		page.shapes.map((shape, index) => {
			if (!list || !shape.rotation) return [shape.id, index] as const;
			const { pinX, pinY } = shape.rotation;
			return [shape.id, listPosition(style === 'vertical-list' ? 2 : 0, pinX, pinY)] as const;
		}),
	);
	const memberIds = [...shapeIds].sort((a, b) => order.get(a)! - order.get(b)!);
	const paperUnit = 1 / (page.drawingToPageScale ?? 1);
	return {
		type: 'insert-container',
		pageId: page.id,
		shapeId,
		memberIds,
		style,
		heading,
		...(paperUnit === 1 ? {} : { paperUnit }),
		...(memberIds.length
			? {}
			: {
					box: drawingBox(page, {
						x: page.width / 2,
						y: page.height / 2,
						...EMPTY_CONTAINER,
					}),
				}),
	};
}

/** Insert a list around evenly spaced shapes. Plan ordinary move commands so the same locks,
 * connector updates, scale and undo transaction apply as when the shapes move individually. */
export function visioContainerInsertionEdits(
	page: VisioPage,
	command: VisioInsertContainerEdit,
): VisioEdit[] {
	const vertical = command.style === 'vertical-list';
	if ((!vertical && command.style !== 'horizontal-list') || !command.memberIds.length)
		return [command];
	const gap = VISIO_LIST_SPACING;
	const members = command.memberIds.map((id) => {
		const shape = topLevel(page, id);
		if (!shape?.rotation) throw new Error('A list item must have a position on the current page.');
		const bounds = visioShapePageBounds(shape);
		return { shape, bounds, width: bounds.maxX - bounds.minX, height: bounds.maxY - bounds.minY };
	});
	const span = (sizes: number[]) => sizes.reduce((a, b) => a + b, 0) + (sizes.length - 1) * gap;
	const widths = members.map((m) => m.width),
		heights = members.map((m) => m.height);
	const width = vertical ? Math.max(...widths) : span(widths);
	const height = vertical ? span(heights) : Math.max(...heights);
	const margin = VISIO_CONTAINER_MARGIN;
	const left = clamp(
		Math.min(...members.map((m) => m.bounds.minX)),
		margin,
		page.width - width - margin,
	);
	const bottom = clamp(
		Math.max(...members.map((m) => m.bounds.maxY)) - height,
		margin,
		page.height - height - margin - VISIO_CONTAINER_HEADING,
	);
	let offset = 0;
	const moves: VisioEdit[] = [];
	for (const member of members) {
		const { shape, bounds } = member;
		// Alignment 0, as Visio's own lists write it: left of a vertical list, top of a horizontal one.
		const x = left + (vertical ? member.width / 2 : offset + member.width / 2);
		const y =
			bottom + (vertical ? height - offset - member.height / 2 : height - member.height / 2);
		offset += (vertical ? member.height : member.width) + gap;
		const dx = x - (bounds.minX + bounds.maxX) / 2,
			dy = y - (bounds.minY + bounds.maxY) / 2;
		if (Math.abs(dx) + Math.abs(dy) < 1e-9) continue;
		moves.push(
			visioPageEditToDrawing(page, {
				type: 'move-shape',
				pageId: page.id,
				shapeId: shape.id,
				x: shape.rotation!.pinX + dx,
				y: shape.rotation!.pinY + dy,
			}),
		);
	}
	return [...moves, command];
}

/**
 * Insert > Callout for exactly one selected top-level 2D shape: the callout sits above and to the
 * right of it, kept on the page, with a leader glued to both. Core refuses unsupported targets.
 */
export function visioCalloutCommand(
	page: VisioPage,
	shapeIds: readonly string[],
	style: VisioCalloutStyle,
	text = '',
): VisioInsertCalloutEdit | undefined {
	if (shapeIds.length !== 1) return undefined;
	const target = topLevel(page, shapeIds[0]!);
	if (!target || !visioShows(target) || target.kind === 'connector' || !(target.width > 0))
		return undefined;
	if (!(target.height > 0)) return undefined;
	let shapeId: string;
	try {
		shapeId = visioNextShapeId(page);
	} catch {
		return undefined;
	}
	if (Number(shapeId) >= 4294967295) return undefined;
	const box = visioShapePageBounds(target);
	const { width, height } = CALLOUT;
	const x = clamp(box.maxX + CALLOUT_OFFSET + width / 2, width / 2, page.width - width / 2);
	const y = clamp(box.maxY + CALLOUT_OFFSET + height / 2, height / 2, page.height - height / 2);
	return {
		type: 'insert-callout',
		pageId: page.id,
		shapeId,
		leaderId: String(Number(shapeId) + 1),
		targetId: target.id,
		style,
		text,
		box: drawingBox(page, { x, y, width, height }),
	};
}

/**
 * Cross-functional frames contain lists, which contain the lanes and separators. Walk both
 * kinds of membership so the frame, list bounds and lane contents translate together.
 */
export function visioWithContainerMembers(page: VisioPage, ids: readonly string[]): string[] {
	const result = [...ids];
	const seen = new Set(ids);
	for (let index = 0; index < result.length && result.length <= 1000; index++) {
		const structure = topLevel(page, result[index]!)?.structure;
		if (structure?.type !== 'container' && structure?.type !== 'list') continue;
		const loose = structure.type === 'list' ? structure.looseMemberIds : undefined;
		for (const member of loose ? [...structure.memberIds, ...loose] : structure.memberIds)
			if (!seen.has(member) && topLevel(page, member)) {
				seen.add(member);
				result.push(member);
				if (result.length > 1000) return result;
			}
	}
	return result;
}

/** Edits that put a shape somewhere new, which a container may need to notice. */
const PLACING_EDITS = new Set<string>([
	'move-shape',
	'resize-shape',
	'create-rectangle',
	'create-ellipse',
	'create-text-box',
	'create-path',
	'insert-master-instance',
	'drop-stencil-master',
]);
/**
 * The edit that keeps containers in step with a placing transaction: shapes dropped fully inside
 * a container join it, members moved out leave it and containers grow to fit. Appended after the
 * move, resize or create edits of the same transaction, so one undo reverts all of it. `undefined`
 * when the page has no container or no edit places a shape.
 */
export function visioContainerUpkeep(
	page: VisioPage,
	edits: readonly { type: string; pageId?: string; shapeId?: string }[],
): VisioReconcileContainersEdit | undefined {
	if (
		!page.shapes.some(
			(shape) =>
				shape.structure?.type === 'container' ||
				(shape.structure?.type === 'list' && shape.structure.editable),
		)
	)
		return undefined;
	const shapeIds = new Set<string>();
	for (const edit of edits)
		if (PLACING_EDITS.has(edit.type) && edit.pageId === page.id && edit.shapeId)
			shapeIds.add(edit.shapeId);
	return shapeIds.size
		? { type: 'reconcile-containers', pageId: page.id, shapeIds: [...shapeIds] }
		: undefined;
}

/** Shapes that go with the selection on delete: a callout's own leader connector. */
export function visioWithCalloutLeaders(page: VisioPage, ids: readonly string[]): string[] {
	const result = [...ids];
	for (const id of ids) {
		const structure = topLevel(page, id)?.structure;
		const leader = structure?.type === 'callout' ? structure.leaderId : undefined;
		if (
			leader &&
			!result.includes(leader) &&
			topLevel(page, leader) &&
			page.connectors.some(
				(connection) => connection.fromShapeId === leader && connection.toShapeId === id,
			)
		)
			result.push(leader);
	}
	return result;
}
