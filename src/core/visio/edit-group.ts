import type { VisioGroupShapesEdit, VisioUngroupShapeEdit } from './edit-group-commands';
import { attribute, children } from './sheet';
import { fail } from './package-common';
import { cells, numeric, setCell, editableCell, protectedShape } from './edit-geometry-admission';
import { assertResolvedLayerMember, assertShapeLocks } from './edit-style-admission';
import { applyShapeCreationStyles } from './edit-shape-create';
import { assertFollowedGlueTree, groupConnector, proveLocalShapeTree } from './edit-group-rotation';
import { shiftGroupConnector } from './edit-group-connector';
import {
	proveConnector,
	unglueConnector,
	connectRows,
	glueShape,
	triggerName,
} from './edit-connector';
import type { End } from './edit-connector-layout';
import { rerouteConnector, routeOf } from './edit-connector-reroute';
import { isNativeGlueCell } from './edit-connector-glue';
import { ungroupedRoute } from './edit-group-route';
import type { VisioRoutePoint } from './connector-route';
import { effectiveCells, registerStencilShape } from './edit-stencil-connector';
import {
	assertParentIndependent,
	eachGroupFormula as eachFormula,
	isSheet,
} from './edit-group-formulas';
import { pagePoint } from './edit-connector-world';
import { transform } from './geometry';
import { placeInstance } from './edit-instance-shape';
import type { GroupInstance } from './edit-instance-group';
import type { InstancePoseEdit } from './edit-instance-geometry';

const clean = (value: number) => (Math.abs(value) < 1e-12 ? 0 : value);
type Instances = ReadonlyMap<Element, GroupInstance>;
const NONE: Instances = new Map();

function topLevel(root: Element): Element[] {
	const containers = children(root, 'Shapes');
	if (containers.length !== 1)
		fail('UNSUPPORTED_GROUP_EDIT', 'One local Shapes container is required.');
	return children(containers[0], 'Shape');
}
function ownerId(owner: Element | undefined): string | undefined {
	return owner ? attribute(owner, 'ID') : undefined;
}
/** Shared sheet admission: locks (including LockGroup). The caller checks the locks of the layers. */
function assertGroupable(shape: Element, document: Element): void {
	protectedShape(shape, document);
	assertShapeLocks(shape, document, ['LockGroup']);
	assertResolvedLayerMember(shape, document);
}
const transformOf = (shape: Element, instances: Instances = NONE) => {
	// A stencil instance keeps most transform cells in its master; its view has them in effect.
	const local = groupConnector(shape)
		? effectiveCells(shape)
		: cells(instances.get(shape)?.view ?? shape);
	const width = numeric(local.get('Width')),
		height = numeric(local.get('Height'));
	return {
		width,
		height,
		pinX: numeric(local.get('PinX'), width / 2),
		pinY: numeric(local.get('PinY'), height / 2),
		angle: numeric(local.get('Angle'), 0),
		flipX: numeric(local.get('FlipX'), 0) !== 0,
		flipY: numeric(local.get('FlipY'), 0) !== 0,
		matrix: transform(
			numeric(local.get('PinX'), width / 2),
			numeric(local.get('PinY'), height / 2),
			numeric(local.get('LocPinX'), width / 2),
			numeric(local.get('LocPinY'), height / 2),
			numeric(local.get('Angle'), 0),
			numeric(local.get('FlipX'), 0) !== 0,
			numeric(local.get('FlipY'), 0) !== 0,
		),
	};
};

/**
 * A cell of a proven connector that only reads the connector itself, or glues it: a shift of its
 * ends keeps the first and Visio's glue functions name no parent.
 */
const isOwnConnectorCell = (
	node: Element,
	owner: Element | undefined,
	references: readonly { shapeId?: string; cell: string }[],
): boolean =>
	!!owner &&
	!!groupConnector(owner) &&
	(isNativeGlueCell(attribute(node, 'N') ?? '', attribute(node, 'F') ?? '') ||
		references.every(
			(ref) =>
				(ref.shapeId === undefined || ref.shapeId === ownerId(owner)) && !ref.cell.includes('!'),
		));

/** The page-space bounds of top-level sheets' alignment boxes (through pin, rotation and flips). */
export function visioShapeBounds(
	shapes: readonly Element[],
	instances: Instances = NONE,
): {
	minX: number;
	minY: number;
	maxX: number;
	maxY: number;
} {
	let minX = Infinity,
		minY = Infinity,
		maxX = -Infinity,
		maxY = -Infinity;
	for (const shape of shapes) {
		const box = transformOf(shape, instances);
		const [a, b, c, d, e, f] = box.matrix;
		for (const [x, y] of [
			[0, 0],
			[box.width, 0],
			[0, box.height],
			[box.width, box.height],
		] as const) {
			const px = a * x + c * y + e,
				py = b * x + d * y + f;
			minX = Math.min(minX, px);
			maxX = Math.max(maxX, px);
			minY = Math.min(minY, py);
			maxY = Math.max(maxY, py);
		}
	}
	return { minX, minY, maxX, maxY };
}

/** Native Group: the new sheet bounds the members' alignment boxes and owns them in its
 * Shapes container. Member pins move into group-local inches; every other cell is preserved.
 * `instances` are the stencil members the caller proved (`groupInstances`): each stays an
 * instance of its master and takes its group-local pin as a local value.
 */
export function groupVisioShapes(
	root: Element,
	document: Element,
	edit: VisioGroupShapesEdit,
	check: () => void,
	instances: Instances = NONE,
): boolean {
	check();
	const siblings = topLevel(root);
	for (const node of Array.from(root.getElementsByTagName('*')))
		if (isSheet(node) && attribute(node, 'ID') === edit.shapeId)
			fail('INVALID_SHAPE_ID', 'The new group ID already exists on the page.');
	const wanted = new Set(edit.memberIds);
	const members = siblings.filter((shape) => wanted.has(attribute(shape, 'ID') ?? ''));
	if (members.length !== wanted.size)
		fail('EDIT_TARGET_NOT_FOUND', 'Group members must be unique top-level local shapes.');
	const memberIds = new Set<string>(),
		subtree = new Set<string>();
	for (const member of members) {
		for (const id of proveLocalShapeTree(member, check)) subtree.add(id);
		memberIds.add(attribute(member, 'ID')!);
		if (instances.has(member)) continue;
		if (groupConnector(member)) {
			assertShapeLocks(member, document, ['LockGroup']);
			continue;
		}
		assertGroupable(member, document);
		for (const name of ['PinX', 'PinY']) editableCell(cells(member).get(name));
	}
	// A connector glued to a member from outside keeps naming that member and stays where it is.
	assertFollowedGlueTree(
		root,
		subtree,
		undefined,
		'A connector can be grouped only with the shapes it is glued to.',
	);
	eachFormula(root, check, (node, owner, facts) => {
		const from = ownerId(owner);
		if (isOwnConnectorCell(node, owner, facts.references)) return;
		assertParentIndependent(facts, from, subtree);
		for (const ref of facts.references) {
			const target = ref.shapeId ?? from;
			if (target && memberIds.has(target) && /^(pin|begin|end)[xy]$/i.test(ref.cell))
				fail('UNSUPPORTED_GROUP_EDIT', 'Formulas depend on a member position.');
			if (!ref.shapeId && ref.cell.includes('!') && from && subtree.has(from))
				fail('UNSUPPORTED_GROUP_EDIT', 'Member formulas reference page or document sheets.');
		}
	});
	const { minX, minY, maxX, maxY } = visioShapeBounds(members, instances);
	const plans = members.map((member) => {
		const box = transformOf(member, instances);
		return { member, pinX: box.pinX, pinY: box.pinY };
	});
	const width = maxX - minX,
		height = maxY - minY;
	// Visio 16.0 gives collinear horizontal or vertical lines a zero-height or zero-width group box
	// centered at their midpoint (e.g. Width=5, Height=0 for two lines at Y=2).
	const positiveExtent =
		width >= 0 &&
		height >= 0 &&
		(width > 0 && height > 0
			? true
			: members.every((m) => groupConnector(m)) && (width > 0 || height > 0));
	if (!positiveExtent || ![minX, minY, maxX, maxY].every((v) => Math.abs(v) <= 1e6))
		fail('UNSUPPORTED_GROUP_EDIT', 'Group bounds must be positive and within coordinate limits.');
	// No mutation occurs until every member, lock, glue and formula proof has succeeded.
	check();
	const doc = root.ownerDocument!;
	const group = doc.createElementNS(root.namespaceURI, 'Shape');
	group.setAttribute('ID', edit.shapeId);
	group.setAttribute('Type', 'Group');
	applyShapeCreationStyles(group, document);
	for (const [name, value, formula] of [
		['PinX', minX + width / 2],
		['PinY', minY + height / 2],
		['Width', width],
		['Height', height],
		['LocPinX', width / 2, 'Width*0.5'],
		['LocPinY', height / 2, 'Height*0.5'],
		['Angle', 0],
		['FlipX', 0],
		['FlipY', 0],
		['ResizeMode', 0],
		// As Visio marks its groups. Without it, Visio lets go of dynamic glue inside when the group moves.
		['ObjType', 8],
	] as const)
		setCell(group, name, value, formula);
	const inner = doc.createElementNS(root.namespaceURI, 'Shapes');
	group.appendChild(inner);
	// Visio places the new group at the stacking position of its topmost member.
	const topmost = members[members.length - 1]!;
	topmost.parentNode!.insertBefore(group, topmost);
	for (const plan of plans) {
		const x = clean(plan.pinX - minX),
			y = clean(plan.pinY - minY);
		const instance = instances.get(plan.member);
		if (groupConnector(plan.member)) shiftGroupConnector(root, plan.member, -minX, -minY, check);
		else if (instance) placeInstance(instance, x, y, check);
		else {
			setCell(plan.member, 'PinX', x);
			setCell(plan.member, 'PinY', y);
		}
		inner.appendChild(plan.member);
	}
	return true;
}

/**
 * Lets go of the connectors glued to the group itself, which ungrouping removes: each such end
 * stays where it is as a free end, as in Visio (`__fixtures__/group-glue-native.json`). Glue to the
 * members is kept.
 */
function releaseGroupGlue(root: Element, groupId: string, check: () => void): void {
	const glued = new Set<string>();
	for (const row of connectRows(root)) {
		if (attribute(row, 'FromSheet') === groupId)
			fail('UNSUPPORTED_GROUP_EDIT', 'The group itself is glued to another shape.');
		if (attribute(row, 'ToSheet') === groupId) glued.add(attribute(row, 'FromSheet') ?? '');
	}
	for (const id of glued) {
		check();
		const shape = glueShape(root, id);
		const line = (shape && groupConnector(shape)) || proveConnector(root, id, shape);
		const ends = (['begin', 'end'] as const satisfies readonly End[]).filter(
			(end) => line.ends[end]?.target === groupId,
		);
		unglueConnector(root, line, ends);
		// The trigger names the group, and Visio leaves its value.
		for (const end of ends) cells(line.shape).get(triggerName(end))?.removeAttribute('F');
	}
}

/** Native Ungroup: direct members return to page coordinates through the group's pin,
 * rotation and flips; the group sheet (with its own data) is removed. A stencil member
 * (`instances`) takes its page pin as a local value. Out of a rotated or flipped group its angle
 * and flips change as those of a plain member do; they are returned as `poses`, with its pin in
 * place, for the caller to write, which refreshes what its master computes. `connect` then lays the
 * connectors out between the shapes as they are by that time.
 * Out of such a group a straight connector is drawn again between its ends, by its master's
 * formulas when it has one, and a bent or curved one keeps its route (`ungroupedRoute`), as in
 * Visio (`__fixtures__/group-lines-native.json`).
 */
export function ungroupVisioShape(
	root: Element,
	document: Element,
	edit: VisioUngroupShapeEdit,
	check: () => void,
	instances: Instances = NONE,
): { poses: readonly InstancePoseEdit[]; connect: () => void } {
	check();
	const candidates = topLevel(root).filter((shape) => attribute(shape, 'ID') === edit.shapeId);
	if (candidates.length !== 1 || attribute(candidates[0], 'Type') !== 'Group')
		fail('EDIT_TARGET_NOT_FOUND', 'A unique top-level local group is required.');
	const group = candidates[0]!;
	const members = children(children(group, 'Shapes')[0], 'Shape');
	if (!members.length) fail('UNSUPPORTED_GROUP_EDIT', 'The group has no member shapes.');
	const subtree = proveLocalShapeTree(group, check);
	assertGroupable(group, document);
	if (
		children(group, 'Section').some((section) => attribute(section, 'N') === 'Geometry') ||
		children(group, 'Text').some((text) => (text.textContent ?? '').trim())
	)
		fail('UNSUPPORTED_GROUP_EDIT', 'Groups with their own geometry or text cannot be ungrouped.');
	releaseGroupGlue(root, edit.shapeId, check);
	assertFollowedGlueTree(
		root,
		subtree,
		undefined,
		'A connector in the group is glued to a shape outside it.',
	);
	const memberIds = new Set(members.map((member) => attribute(member, 'ID')!));
	const changing = /^(pinx|piny|beginx|beginy|endx|endy|angle|flipx|flipy)$/i;
	// Native members keep group-scaling formulas such as Width = Sheet.5!Width*0.5. Ungrouping
	// converts those (and only those) to their cached values, as Visio does.
	const scaling = new Set<Element>();
	eachFormula(root, check, (node, owner, facts) => {
		const from = ownerId(owner);
		if (isOwnConnectorCell(node, owner, facts.references)) return;
		const analysis = facts.analysis;
		const direct =
			owner && memberIds.has(from ?? '') && node.parentNode === owner && node.localName === 'Cell';
		const groupScale =
			direct &&
			!!analysis &&
			(groupConnector(owner) ? /^(Begin|End)[XY]$/ : /^(PinX|PinY|Width|Height)$/).test(
				attribute(node, 'N') ?? '',
			) &&
			!analysis.guarded &&
			!analysis.unsupportedFunctions.length &&
			analysis.references.length > 0 &&
			analysis.references.every(
				(ref) => ref.shapeId === edit.shapeId && /^(width|height)$/i.test(ref.cell),
			);
		if (groupScale) {
			scaling.add(node);
			return;
		}
		assertParentIndependent(facts, from, subtree);
		if (direct && changing.test(attribute(node, 'N') ?? ''))
			fail('UNSUPPORTED_GROUP_EDIT', 'Member transform formulas cannot be ungrouped safely.');
		for (const ref of facts.references) {
			const target = ref.shapeId ?? from;
			if (ref.shapeId === edit.shapeId)
				fail('UNSUPPORTED_GROUP_EDIT', 'Formulas reference the group sheet being removed.');
			if (target && memberIds.has(target) && changing.test(ref.cell))
				fail('UNSUPPORTED_GROUP_EDIT', 'Formulas depend on a member position or rotation.');
		}
	});
	for (const member of members) {
		if (instances.has(member) || groupConnector(member)) continue;
		const local = cells(member);
		for (const name of ['PinX', 'PinY', 'Angle', 'FlipX', 'FlipY']) {
			const cell = local.get(name);
			if (!cell || !scaling.has(cell)) editableCell(cell);
		}
		protectedShape(member, document);
	}
	const parent = transformOf(group);
	const [a, b, c, d, e, f] = parent.matrix;
	const oneFlip = parent.flipX !== parent.flipY;
	const turned = parent.angle !== 0 || parent.flipX || parent.flipY;
	const routes = new Map<Element, readonly VisioRoutePoint[]>();
	if (turned)
		for (const member of members) {
			const route = groupConnector(member) && routeOf(member);
			if (!route || route === 'straight') continue;
			routes.set(
				member,
				ungroupedRoute(member, parent.matrix, route, member.hasAttribute('Master')),
			);
		}
	const plans = members.map((member) => {
		const box = transformOf(member, instances);
		let angle = parent.angle + (oneFlip ? -box.angle : box.angle);
		angle = Math.atan2(Math.sin(angle), Math.cos(angle));
		if (Math.abs(Math.abs(angle) - Math.PI) < 1e-12) angle = Math.PI;
		const plan = {
			member,
			pinX: clean(a * box.pinX + c * box.pinY + e),
			pinY: clean(b * box.pinX + d * box.pinY + f),
			angle: clean(angle),
			flipX: box.flipX !== parent.flipX ? 1 : 0,
			flipY: box.flipY !== parent.flipY ? 1 : 0,
			box,
		};
		if (![plan.pinX, plan.pinY].every((value) => Math.abs(value) <= 1e6))
			fail('UNSUPPORTED_GROUP_EDIT', 'Ungrouped pins exceed coordinate limits.');
		return plan;
	});
	// Where the ends of a line are on the page, read before it leaves the group's frame.
	const pageEnds = new Map(
		turned
			? members.flatMap((member) => {
					if (!groupConnector(member)) return [];
					const local = effectiveCells(member);
					const at = (end: string) =>
						pagePoint(parent.matrix, {
							x: numeric(local.get(`${end}X`)),
							y: numeric(local.get(`${end}Y`)),
						});
					return [[member, { begin: at('Begin'), end: at('End') }] as const];
				})
			: [],
	);
	check();
	const poses: InstancePoseEdit[] = [];
	for (const node of scaling) node.removeAttribute('F');
	const container = group.parentNode!;
	for (const plan of plans) {
		const instance = instances.get(plan.member);
		if (groupConnector(plan.member)) {
			if (!turned) shiftGroupConnector(root, plan.member, clean(e), clean(f), check);
			container.insertBefore(plan.member, group);
			continue;
		}
		if (instance) {
			placeInstance(instance, plan.pinX, plan.pinY, check);
			container.insertBefore(plan.member, group);
			if (turned)
				poses.push({
					type: 'pose-shape',
					pageId: edit.pageId,
					shapeId: attribute(plan.member, 'ID')!,
					angle: plan.angle,
					flipX: plan.flipX !== 0,
					flipY: plan.flipY !== 0,
				});
			continue;
		}
		setCell(plan.member, 'PinX', plan.pinX);
		setCell(plan.member, 'PinY', plan.pinY);
		if (plan.angle !== plan.box.angle || cells(plan.member).has('Angle'))
			setCell(plan.member, 'Angle', plan.angle);
		for (const [name, value, before] of [
			['FlipX', plan.flipX, plan.box.flipX],
			['FlipY', plan.flipY, plan.box.flipY],
		] as const)
			if (value !== (before ? 1 : 0)) setCell(plan.member, name, value);
		container.insertBefore(plan.member, group);
	}
	container.removeChild(group);
	const connect = () => {
		if (!turned) return;
		for (const [instance, { template }] of instances) registerStencilShape(instance, template);
		for (const { member } of plans) {
			const line = groupConnector(member);
			if (line)
				rerouteConnector(new Map([[edit.pageId, root]]), edit.pageId, line, check, {
					free: pageEnds.get(member)!,
					...(routes.has(member) ? { path: routes.get(member)! } : {}),
				});
		}
	};
	return { poses, connect };
}
