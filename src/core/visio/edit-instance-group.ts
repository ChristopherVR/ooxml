import { executableCellFormula } from './cell-formula';
import { registerStencilShape, stencilTemplate } from './edit-stencil-connector';
import { isStencilLine } from './edit-stencil-line';
import type { VisioEdit } from './edit-commands';
import { connectRows, topShape } from './edit-connector';
import { shapeChain } from './edit-connector-world';
import { groupConnector, markStencilMember } from './edit-group-rotation';
import { isDrawnConnector, prepareGroupConnector } from './edit-group-connector';
import { assertInstanceLayersUnlocked } from './edit-instance-format';
import {
	instanceCell,
	instanceFlag,
	instanceView,
	pageShapes,
	type StencilInstance,
} from './edit-instance-shape';
import type { MasterTemplate } from './edit-text-instance';
import { visioFormulaFunctions } from './formula-functions';
import type { VisioPackage } from './package';
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';

/** Functions whose value depends on which sheet is the parent: grouping changes it. */
export const VISIO_PARENT_FUNCTIONS: ReadonlySet<string> = new Set([
	'PARENT',
	'PAR',
	'LOCTOPAR',
	'ANGLETOPAR',
	'LOCTOLOC',
	'ANGLETOLOC',
]);

/** The transform cells a group needs from a member, in effect for a stencil instance. */
const TRANSFORM = [
	'PinX',
	'PinY',
	'Width',
	'Height',
	'LocPinX',
	'LocPinY',
	'Angle',
	'FlipX',
	'FlipY',
] as const;

/** A stencil member of a group, with a stand-in that carries its transform cells in effect. */
export interface GroupInstance extends StencilInstance {
	view: Element;
}

async function prove(
	pkg: VisioPackage,
	pageId: string,
	instance: Element,
	template: MasterTemplate,
	/** Grouping or ungrouping changes the member's parent; moving its group does not. */
	regroup: boolean,
	/** The other members of a group that is being made. */
	members: readonly Element[] | undefined,
): Promise<GroupInstance> {
	const refuse = (message: string): never => fail('UNSUPPORTED_GROUP_EDIT', message);
	if (['1', 'true'].includes(attribute(instance, 'Del') ?? ''))
		refuse('A stencil shape is deleted.');
	let master: Element;
	try {
		master = await template(attribute(instance, 'Master')!);
	} catch (error) {
		if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
		return refuse('The master of a stencil shape cannot be resolved.');
	}
	const target = { instance, template: master };
	if (
		['BeginX', 'EndX'].some((name) => instanceCell(target, name)) &&
		!prepareGroupConnector(instance, master, members)
	)
		refuse('A line of a stencil whose master has shapes of its own cannot be part of a group.');
	const layers = children(instance, 'Cell').find((cell) => attribute(cell, 'N') === 'LayerMember');
	await assertInstanceLayersUnlocked(pkg, pageId, attribute(layers, 'V'));
	if (regroup) {
		if (instanceFlag(target, 'LockGroup') !== 0)
			fail('EDIT_PROTECTED_CELL', 'The stencil shape is protected against grouping.');
		// A master formula that reads its parent sheet would change value with the new parent.
		if (groupConnector(instance) && !isStencilLine(instance)) return target as GroupInstance;
		for (const node of [master, ...Array.from(master.getElementsByTagName('*'))]) {
			const source = executableCellFormula(attribute(node, 'F'));
			if (source && visioFormulaFunctions(source).some((name) => VISIO_PARENT_FUNCTIONS.has(name)))
				refuse('The stencil shape computes cells from the sheet it sits in.');
		}
	}
	if (groupConnector(instance)) return target as GroupInstance;
	const view = instanceView(target, TRANSFORM);
	if (
		!TRANSFORM.slice(0, 4).every((name) =>
			children(view, 'Cell').some((cell) => attribute(cell, 'N') === name),
		)
	)
		refuse('A stencil shape has no size or position to group.');
	markStencilMember(instance);
	return { ...target, view };
}

/** The stencil instances inside a shape tree; their own sub-shapes belong to them. */
function instancesIn(top: Element): Element[] {
	const found: Element[] = [];
	const pending = [top];
	while (pending.length) {
		const shape = pending.pop()!;
		if (shape.hasAttribute('Master') || (shape !== top && isDrawnConnector(shape))) {
			found.push(shape);
			continue;
		}
		for (const container of children(shape, 'Shapes'))
			pending.push(...children(container, 'Shape'));
	}
	return found;
}

async function resolveMaster(
	shape: Element,
	template: MasterTemplate,
): Promise<Element | undefined> {
	try {
		return await template(attribute(shape, 'Master')!);
	} catch (error) {
		if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
		return undefined;
	}
}

/**
 * An end of a connector can hold a stencil shape in a group, whose size and pin are its master's
 * until it has its own.
 */
async function registerHeldTargets(
	root: Element,
	connectors: ReadonlySet<string>,
	template: MasterTemplate,
	check: () => void,
): Promise<void> {
	for (const row of connectRows(root)) {
		if (!connectors.has(attribute(row, 'FromSheet') ?? '')) continue;
		check();
		const chain = shapeChain(root, attribute(row, 'ToSheet') ?? '');
		const held = chain && chain.length > 1 ? chain.at(-1)! : undefined;
		if (!held?.hasAttribute('Master') || stencilTemplate(held)) continue;
		const master = await resolveMaster(held, template);
		if (master) registerStencilShape(held, master);
	}
}

/** Prepare grouped connectors glued to an edited shape outside their group so rerouting updates them. */
async function prepareExternalGroupConnectors(
	root: Element,
	shapeId: string,
	template: MasterTemplate,
	check: () => void,
): Promise<void> {
	const targetIds = new Set<string>([shapeId]);
	const pending = [topShape(root, shapeId)];
	while (pending.length) {
		check();
		const node = pending.pop();
		if (!node) continue;
		const id = attribute(node, 'ID');
		if (id) targetIds.add(id);
		for (const container of children(node, 'Shapes')) pending.push(...children(container, 'Shape'));
	}
	const followers = new Set<string>();
	for (const row of connectRows(root)) {
		const fromId = attribute(row, 'FromSheet');
		if (fromId && targetIds.has(attribute(row, 'ToSheet') ?? '')) followers.add(fromId);
	}
	await registerHeldTargets(root, followers, template, check);
	for (const fromId of followers) {
		const chain = shapeChain(root, fromId);
		if (!chain || chain.length <= 1) continue;
		const connector = chain.at(-1)!;
		if (groupConnector(connector)) continue;
		if (connector.hasAttribute('Master')) {
			const master = await resolveMaster(connector, template);
			if (master) prepareGroupConnector(connector, master);
		} else if (isDrawnConnector(connector)) {
			prepareGroupConnector(connector, undefined);
		}
	}
}

/**
 * The stencil instances that group, ungroup, move or rotate commands reach: members to be
 * grouped, and the instances inside a group that is ungrouped, moved or rotated. Each is proved
 * to be a 2D shape of a resolvable master, free to group and off locked layers. Visio keeps a
 * grouped stencil shape an instance of its master, and so does this editor.
 */
export async function groupInstances(
	pkg: VisioPackage,
	roots: ReadonlyMap<string, Element>,
	commands: readonly VisioEdit[],
	template: MasterTemplate,
	check: () => void,
): Promise<Map<Element, GroupInstance>> {
	const result = new Map<Element, GroupInstance>();
	for (const command of commands) {
		check();
		if (!('pageId' in command) || !command.pageId) continue;
		const root = roots.get(command.pageId);
		if (!root) continue;
		if (
			command.type === 'move-shape' ||
			command.type === 'resize-shape' ||
			command.type === 'rotate-shape' ||
			command.type === 'flip-shape' ||
			command.type === 'ungroup-shape' ||
			command.type === 'add-connection-point' ||
			command.type === 'delete-connection-point'
		)
			await prepareExternalGroupConnectors(root, command.shapeId, template, check);
		const grouping = command.type === 'group-shapes';
		if (
			!grouping &&
			command.type !== 'ungroup-shape' &&
			command.type !== 'move-shape' &&
			command.type !== 'rotate-shape'
		)
			continue;
		const ids = new Set(grouping ? command.memberIds : [command.shapeId]);
		for (const shape of pageShapes(root)) {
			if (!ids.has(attribute(shape, 'ID') ?? '')) continue;
			const members = grouping
				? pageShapes(root).filter((item) => ids.has(attribute(item, 'ID') ?? ''))
				: undefined;
			// A top-level instance that is moved or rotated takes the instance path, not this one.
			const instances =
				shape.hasAttribute('Master') || (grouping && isDrawnConnector(shape))
					? grouping
						? [shape]
						: []
					: instancesIn(shape);
			const regroup = grouping || command.type === 'ungroup-shape';
			await registerHeldTargets(
				root,
				new Set(instances.map((instance) => attribute(instance, 'ID') ?? '')),
				template,
				check,
			);
			for (const instance of instances)
				if (instance.hasAttribute('Master')) {
					if (result.has(instance)) continue;
					const proven = await prove(pkg, command.pageId, instance, template, regroup, members);
					if (!groupConnector(instance)) result.set(instance, proven);
				} else {
					prepareGroupConnector(instance, undefined, members);
					const layers = children(instance, 'Cell').find(
						(cell) => attribute(cell, 'N') === 'LayerMember',
					);
					await assertInstanceLayersUnlocked(pkg, command.pageId, attribute(layers, 'V'));
				}
		}
	}
	return result;
}
