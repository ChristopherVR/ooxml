import { VisioPackageError } from './package-common';
import { cells, numeric } from './edit-geometry-cells';
import { applyGeometryEdit } from './edit-geometry';
import {
	VISIO_LIST_SPACING,
	VISIO_CONTAINER_HEADING_ROW,
	VISIO_CONTAINER_MARGIN,
	VISIO_CONTAINER_MARGIN_ROW,
} from './edit-diagram-parts-commands';
import { boundsOf, type Box } from './edit-container-fit';
import {
	containerMembersOf,
	isContainerSheet,
	isLockedContainer,
	shapeIdOf,
	topLevelShapes,
	userValue,
} from './edit-container-members';

const EPSILON = 1e-6;
/**
 * Whether a list's frame lies along the page: Visio lays out a list that is flipped or turned by half
 * a turn like any other, by the page's directions. One turned otherwise loses its items there.
 */
export const isLevelList = (list: Element): boolean =>
	Math.abs(Math.sin(numeric(cells(list).get('Angle'), 0))) < EPSILON;
const finite = (text: string | undefined, fallback: number): number => {
	const value = text === undefined || text === '' ? NaN : Number(text);
	return Number.isFinite(value) ? value : fallback;
};

/**
 * Where a list's members belong, in drawing inches: one move per member that is not yet in its
 * slot. The slots follow the list's documented cells: `msvSDListDirection` (0 left to right, 1
 * right to left, 2 top to bottom, 3 bottom to top) picks the start corner and the main axis,
 * `msvSDListSpacing` is the constant gap, `msvSDListAlignment` (0, 1, 2 = left/top, centre/middle,
 * right/bottom) lines the items up across, and `msvSDContainerMargin` (plus the heading band on
 * top) keeps them inside the frame. A turned item takes the room of the box around it, as in Visio
 * (`list-layout-native.json`). Undefined when the list cannot be reflowed by proof: locked, turned
 * other than by half a turn, a direction outside 0 to 3, a member that is missing, has no known
 * bounds or is itself a container (its own members would stay behind).
 */
export function planListReflow(
	root: Element,
	list: Element,
): { shapeId: string; dx: number; dy: number }[] | undefined {
	if (isLockedContainer(list) || !isLevelList(list)) return undefined;
	const direction = Number(userValue(list, 'msvSDListDirection'));
	if (![0, 1, 2, 3].includes(direction)) return undefined;
	const gap = finite(userValue(list, 'msvSDListSpacing'), VISIO_LIST_SPACING);
	const margin = finite(userValue(list, VISIO_CONTAINER_MARGIN_ROW), VISIO_CONTAINER_MARGIN);
	const heading = finite(userValue(list, VISIO_CONTAINER_HEADING_ROW), 0);
	const alignment = [0, 1, 2].includes(Number(userValue(list, 'msvSDListAlignment')))
		? Number(userValue(list, 'msvSDListAlignment'))
		: 0;
	const frame = boundsOf([list]);
	if (!frame || gap < 0 || margin < 0 || heading < 0) return undefined;
	const shapes = new Map(topLevelShapes(root).map((shape) => [shapeIdOf(shape), shape]));
	const members: { id: string; box: Box }[] = [];
	for (const id of containerMembersOf(list)) {
		const shape = shapes.get(id);
		const box = shape && boundsOf([shape]);
		if (!shape || !box || isContainerSheet(shape)) return undefined;
		members.push({ id, box });
	}
	const horizontal = direction < 2;
	const forward = direction === 0 || direction === 3 ? 'low' : 'high';
	// Main axis: the first item sits against the start edge (inside the margin).
	const inner: Box = {
		minX: frame.minX + margin,
		maxX: frame.maxX - margin,
		minY: frame.minY + margin,
		maxY: frame.maxY - margin - heading,
	};
	let cursor = horizontal
		? forward === 'low'
			? inner.minX
			: inner.maxX
		: forward === 'low'
			? inner.minY
			: inner.maxY;
	const moves: { shapeId: string; dx: number; dy: number }[] = [];
	for (const { id, box } of members) {
		const width = box.maxX - box.minX,
			height = box.maxY - box.minY;
		let dx = 0,
			dy = 0;
		if (horizontal) {
			const left = forward === 'low' ? cursor : cursor - width;
			cursor = forward === 'low' ? left + width + gap : left - gap;
			// Across: 0 top, 1 middle, 2 bottom.
			const bottom =
				alignment === 0
					? inner.maxY - height
					: alignment === 2
						? inner.minY
						: (inner.minY + inner.maxY - height) / 2;
			dx = left - box.minX;
			dy = bottom - box.minY;
		} else {
			const bottom = forward === 'low' ? cursor : cursor - height;
			cursor = forward === 'low' ? bottom + height + gap : bottom - gap;
			// Across: 0 left, 1 centre, 2 right.
			const left =
				alignment === 0
					? inner.minX
					: alignment === 2
						? inner.maxX - width
						: (inner.minX + inner.maxX - width) / 2;
			dx = left - box.minX;
			dy = bottom - box.minY;
		}
		if (Math.abs(dx) > EPSILON || Math.abs(dy) > EPSILON) moves.push({ shapeId: id, dx, dy });
	}
	return moves;
}

/**
 * Slide a list's members into their slots through the ordinary move command, so glued connectors
 * follow and locks, formulas and inherited positions are judged by the geometry editor. The moves
 * are first tried on a copy of the page: if any is refused nothing changes and this returns
 * false. True when members moved.
 */
export function reflowVisioList(
	roots: ReadonlyMap<string, Element>,
	document: Element,
	pageId: string,
	list: Element,
	check: () => void,
): boolean {
	const root = roots.get(pageId)!;
	const moves = planListReflow(root, list);
	if (!moves?.length) return false;
	const run = (target: ReadonlyMap<string, Element>, page: Element) => {
		const shapes = new Map(topLevelShapes(page).map((shape) => [shapeIdOf(shape), shape]));
		for (const move of moves) {
			const shape = shapes.get(move.shapeId)!;
			applyGeometryEdit(
				target,
				document,
				{
					type: 'move-shape',
					pageId,
					shapeId: move.shapeId,
					x: numeric(cells(shape).get('PinX')) + move.dx,
					y: numeric(cells(shape).get('PinY')) + move.dy,
				},
				check,
			);
		}
	};
	try {
		const trial = root.cloneNode(true) as Element;
		run(new Map([...roots, [pageId, trial]]), trial);
		run(roots, root);
	} catch (error) {
		if (!(error instanceof VisioPackageError)) throw error;
		return false;
	}
	return true;
}
