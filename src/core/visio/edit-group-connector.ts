import { attribute, children } from './sheet';
import { fail, VisioPackageError } from './package-common';
import { isNativeGlueCell } from './edit-connector-glue';
import { markPlannedMemberCell, markGroupConnector, groupConnector } from './edit-group-rotation';
import {
	effectiveCells,
	isDynamicConnectorMaster,
	registerStencilShape,
	stencilTemplate,
} from './edit-stencil-connector';
import { proveConnector, connectRows, topShape } from './edit-connector';
import { shapeChain } from './edit-connector-world';
import { proveConnectorShape } from './edit-connector-reroute';
import { settleDrawnLine } from './edit-line-settle';
import { isStencilLine, shiftStencilLine, stencilLinePath } from './edit-stencil-line';
import { isLineSheet } from './edit-geometry-admission';
import { cells, numeric, setCell } from './edit-geometry-cells';

/** A connector drawn here (no master) that is part of a group. */
export const isDrawnConnector = (shape: Element): boolean =>
	!shape.hasAttribute('Master') &&
	!shape.hasAttribute('MasterShape') &&
	children(shape, 'Cell').some((cell) => attribute(cell, 'N') === 'BeginX');

/** The page a shape is in. A cloned page's nodes still name the document it was cloned from. */
function pageOf(shape: Element): Element {
	let node = shape;
	while (node.parentNode?.nodeType === 1) node = node.parentNode as Element;
	return node;
}

/** A share of the group's width or height, as Visio places a member or a free end in its group. */
const scalesWithGroup = (source: string, group: Element): boolean =>
	/^Sheet\.(\d+)!(?:Width|Height)\*[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[-+]?\d+)?$/i.exec(
		source.replace(/\s+/g, ''),
	)?.[1] === attribute(group, 'ID');

/** A connector moving with its parent. Register exact native glue to siblings or to a top-level
 * shape outside the group (Visio 16.0 keeps both Connect rows and re-routes when the outer shape
 * or group moves); an end that is glued to nothing is a plain point of the parent.
 */
export function prepareGroupConnector(
	shape: Element,
	/** The connector's master; none for a connector drawn here. */
	master: Element | undefined,
	/** The shapes it is about to be grouped with, when it is not in a group yet. */
	members?: readonly Element[],
): boolean {
	if (groupConnector(shape)) return true;
	const refuse = (): never =>
		fail(
			'UNSUPPORTED_GROUP_EDIT',
			'An end of a grouped connector may only be glued to a sibling or top-level 2D shape.',
		);
	const siblings = shape.parentNode as Element;
	const root = pageOf(shape);
	const id = attribute(shape, 'ID')!;
	if (
		(!members && attribute(siblings.parentNode as Element, 'Type') !== 'Group') ||
		(attribute(shape, 'Type') ?? 'Shape') !== 'Shape' ||
		children(shape, 'Shapes').length ||
		(master && children(master, 'Shapes').length) ||
		shape.hasAttribute('MasterShape') ||
		['1', 'true'].includes(attribute(shape, 'Del') ?? '')
	)
		return refuse();
	if (master) {
		registerStencilShape(shape, master);
		if (!isDynamicConnectorMaster(master)) {
			if (!isStencilLine(shape)) return false;
			try {
				stencilLinePath(shape);
			} catch (error) {
				if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
				fail(
					'UNSUPPORTED_GROUP_EDIT',
					'A line of a stencil whose master does not draw it from its two ends cannot be part of a group.',
				);
			}
		}
	}
	const glue = proveConnector(root, id, shape);
	if (!master) {
		settleDrawnLine(shape);
		proveConnectorShape(shape);
	}
	const local = cells(shape);
	const chain = shapeChain(root, id) ?? [shape];
	for (const name of ['begin', 'end'] as const) {
		const end = glue.ends[name];
		if (!end) {
			// A free end is a stored point, which Visio keeps at its place in the group by a formula of
			// the group's size (`Sheet.4!Width*0.56`). Any other formula would be cut off from what it reads.
			const point = name === 'begin' ? ['BeginX', 'BeginY'] : ['EndX', 'EndY'];
			for (const cell of point) {
				const node = local.get(cell);
				const source = attribute(node, 'F') ?? '';
				if (['', 'Inh'].includes(source)) continue;
				if (members || !scalesWithGroup(source, siblings.parentNode as Element)) return refuse();
				markPlannedMemberCell(node!);
			}
			continue;
		}
		const target =
			(members ?? children(siblings, 'Shape')).find(
				(item) => attribute(item, 'ID') === end.target,
			) ?? topShape(root, end.target);
		if (
			!target ||
			chain.includes(target) ||
			groupConnector(target) ||
			!['Shape', 'Group', undefined].includes(attribute(target, 'Type')) ||
			isLineSheet(stencilTemplate(target) ? effectiveCells(target) : cells(target))
		)
			return refuse();
	}
	const rows: Element[] = [];
	for (const row of connectRows(root)) {
		if (attribute(row, 'ToSheet') === id) return refuse();
		if (attribute(row, 'FromSheet') === id) rows.push(row);
	}
	for (const node of children(shape, 'Cell')) {
		if (isNativeGlueCell(attribute(node, 'N') ?? '', attribute(node, 'F') ?? ''))
			markPlannedMemberCell(node);
	}
	markGroupConnector(glue, rows);
	return true;
}

/**
 * Carries a proven connector into or out of a group that is neither turned nor flipped: its ends
 * and pin move with the frame, and its size, path, text and glue stay, as Visio saves it
 * (`__fixtures__/group-internal-connector.xml`). A line of another master computes the pin from
 * its ends with formulas of its own (`shiftStencilLine`).
 */
export function shiftGroupConnector(
	root: Element,
	shape: Element,
	dx: number,
	dy: number,
	check: () => void,
): void {
	if (isStencilLine(shape)) return shiftStencilLine(root, shape, dx, dy, check);
	const effective = stencilTemplate(shape) ? effectiveCells(shape) : cells(shape);
	const local = cells(shape);
	for (const name of ['PinX', 'PinY', 'BeginX', 'BeginY', 'EndX', 'EndY']) {
		const value = numeric(effective.get(name)) + (name.endsWith('X') ? dx : dy);
		const formula = local.has(name) ? attribute(local.get(name), 'F') : 'Inh';
		setCell(shape, name, Math.abs(value) < 1e-12 ? 0 : value, formula);
	}
}
