import { isDataGraphicCallout } from './edit-data-graphic-owner';
import {
	instanceSheet,
	instanceTarget,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import { isNativeGlueCell } from './edit-connector-glue';
import type { MasterTemplate } from './edit-text-instance';
import type { VisioFormulaAst } from './formula';
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';

/** Sub-shapes of one group instance this editor recalculates; a larger group is refused. */
const MAX_MEMBERS = 2_000;

/**
 * The sheets one edit of a stencil instance can reach: the instance itself and, for an instance
 * of a group master, every sub-shape at any depth. A master's formulas name the master's shape
 * IDs (`Sheet.5!Width`), a formula written on the page names the page's (`Sheet.12!Width`);
 * `resolve` maps both onto the instance's sheets.
 */
export interface InstanceScope {
	root: InstanceSheet;
	sheets: readonly InstanceSheet[];
	cells: readonly InstanceCell[];
	owner(cell: InstanceCell): InstanceSheet;
	/** `local`: the formula was written on the page, so `shapeId` is a page shape ID. */
	resolve(
		from: InstanceCell,
		name: string,
		shapeId: string | undefined,
		local: boolean,
	): InstanceCell | undefined;
	/** The edit's effect on other shapes is worked out too (`edit-follow.ts`): nothing is left stale. */
	follow?: {
		/** The formula of a cell as it is evaluated. */
		parse(cell: InstanceCell, source: string, local: boolean): VisioFormulaAst;
		/** Takes the cells out of `affected` that only an unused branch or a theme lookup puts there. */
		settle(
			affected: Set<InstanceCell>,
			seeds: ReadonlySet<InstanceCell>,
			formula: (
				cell: InstanceCell,
			) => { ast: VisioFormulaAst | undefined; local: boolean } | undefined,
		): void;
	};
}

function scopeOf(
	sheets: readonly InstanceSheet[],
	byMaster: ReadonlyMap<string, InstanceSheet>,
): InstanceScope {
	const owners = new Map<InstanceCell, InstanceSheet>();
	const byPage = new Map<string, InstanceSheet>();
	for (const sheet of sheets) {
		const id = attribute(sheet.instance, 'ID');
		if (id !== undefined) byPage.set(id, sheet);
		for (const cell of sheet.cells) owners.set(cell, sheet);
	}
	const owner = (cell: InstanceCell) => owners.get(cell) ?? sheets[0]!;
	return {
		root: sheets[0]!,
		sheets,
		cells: sheets.flatMap((sheet) => sheet.cells),
		owner,
		resolve(from, name, shapeId, local) {
			const sheet = shapeId === undefined ? owner(from) : (local ? byPage : byMaster).get(shapeId);
			return sheet?.byName.get(name.toLowerCase());
		},
	};
}

/** The scope of an instance of a single-shape master. */
export function singleScope(sheet: InstanceSheet): InstanceScope {
	const master = attribute(sheet.template, 'ID');
	return scopeOf([sheet], new Map(master === undefined ? [] : [[master, sheet]]));
}

/** In the master itself all cells are local and shape IDs belong to the same drawing. */
export function masterScope(shape: Element, check: () => void): InstanceScope {
	const sheets: InstanceSheet[] = [];
	const byId = new Map<string, InstanceSheet>();
	const pending = [shape];
	for (const node of pending) {
		check();
		const id = attribute(node, 'ID');
		if (
			!id ||
			byId.has(id) ||
			node.hasAttribute('Master') ||
			node.hasAttribute('MasterShape') ||
			sheets.length >= MAX_MEMBERS ||
			attribute(node, 'Type') === 'Foreign'
		)
			fail('UNSUPPORTED_MASTER_EDIT', 'The master contains an unsupported or ambiguous member.');
		const empty = node.ownerDocument!.createElementNS(node.namespaceURI, 'Shape');
		const sheet = instanceSheet(node, empty, { group: true });
		sheets.push(sheet);
		byId.set(id, sheet);
		for (const part of members(node)) pending.push(part);
	}
	return scopeOf(sheets, byId);
}

/**
 * A group or picture drawn on the page, over an empty master. Members that are stencil shapes
 * keep to themselves: they are left out, and one that reads another shape refuses the edit.
 */
export function localScope(shape: Element, check: () => void): InstanceScope & { whole: boolean } {
	const sheets: InstanceSheet[] = [];
	let whole = true;
	const pending = [shape];
	for (const node of pending) {
		check();
		if (sheets.length >= MAX_MEMBERS)
			fail('UNSUPPORTED_INSTANCE_EDIT', 'The group has too many shapes to change.');
		if (node.hasAttribute('Master') || node.hasAttribute('MasterShape')) {
			whole = false;
			const own = new Set(
				[node, ...Array.from(node.getElementsByTagName('Shape'))].map((item) =>
					attribute(item, 'ID'),
				),
			);
			for (const cell of Array.from(node.getElementsByTagName('*')))
				for (const match of (attribute(cell, 'F') ?? '').matchAll(/\bSheet\.(\d+)!/gi))
					if (
						!own.has(match[1]!) &&
						!isNativeGlueCell(attribute(cell, 'N') ?? '', attribute(cell, 'F')!)
					)
						fail(
							'EDIT_UNSUPPORTED_DEPENDENCY',
							'A stencil shape in the group computes its cells from another shape.',
						);
			continue;
		}
		const empty = node.ownerDocument!.createElementNS(node.namespaceURI, 'Shape');
		sheets.push(instanceSheet(node, empty, { group: true, picture: true }));
		pending.push(...members(node));
	}
	return { ...scopeOf(sheets, new Map()), whole };
}

const members = (shape: Element): Element[] =>
	children(shape, 'Shapes').flatMap((container) => children(container, 'Shape'));

/** Whether a top-level stencil instance is a group: it has sub-shapes of its own. */
export const isGroupInstance = (instance: Element): boolean =>
	attribute(instance, 'Type') === 'Group' || members(instance).length > 0;

/**
 * The scope of a top-level instance of a group master. A master with several top-level shapes
 * has no shape of its own for the group Visio makes on the drop: that group's cells are all
 * local, so its sheet is laid over an empty template.
 */
export async function groupScope(
	instance: Element,
	template: MasterTemplate,
	code = 'UNSUPPORTED_INSTANCE_EDIT',
): Promise<InstanceScope> {
	const masterId = attribute(instance, 'Master')!;
	const resolved = async (masterShapeId?: string): Promise<Element | undefined> => {
		try {
			return await template(masterId, masterShapeId);
		} catch (error) {
			if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_TEXT_EDIT')
				return undefined;
			throw error;
		}
	};
	const sheet = (node: Element, base: Element): InstanceSheet => {
		try {
			return instanceSheet(node, base, { group: true });
		} catch (error) {
			if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_INSTANCE_EDIT')
				fail(code, error.message);
			throw error;
		}
	};
	const sheets: InstanceSheet[] = [];
	const byMaster = new Map<string, InstanceSheet>();
	const add = (node: Element, base: Element) => {
		const item = sheet(node, base);
		sheets.push(item);
		const id = attribute(base, 'ID');
		if (id !== undefined) byMaster.set(id, item);
	};
	const rootTemplate = await resolved();
	if (!rootTemplate && !members(instance).length)
		fail(code, 'The master of this stencil shape cannot be resolved.');
	// No shape of the master stands behind the group of a master with several top-level shapes.
	add(
		instance,
		rootTemplate ?? instance.ownerDocument!.createElementNS(instance.namespaceURI, 'Shape'),
	);
	// The callouts of a data graphic follow the shape by formula and are written again for it.
	const pending = members(instance).filter((member) => !isDataGraphicCallout(member));
	while (pending.length) {
		const node = pending.shift()!;
		if (sheets.length >= MAX_MEMBERS) fail(code, 'The stencil shape has too many parts to change.');
		const masterShapeId = attribute(node, 'MasterShape');
		const base =
			masterShapeId === undefined || node.hasAttribute('Master')
				? undefined
				: await resolved(masterShapeId);
		if (!base) fail(code, 'The stencil shape holds a part that does not come from its master.');
		add(node, base);
		pending.push(...members(node));
	}
	return scopeOf(sheets, byMaster);
}

/** The scope of the top-level stencil instance `shapeId`: one sheet, or a group's. */
export async function instanceScope(
	root: Element,
	shapeId: string,
	template: MasterTemplate,
	code = 'UNSUPPORTED_INSTANCE_EDIT',
): Promise<InstanceScope | undefined> {
	const containers = children(root, 'Shapes');
	const candidates =
		containers.length === 1
			? children(containers[0], 'Shape').filter((shape) => attribute(shape, 'ID') === shapeId)
			: [];
	const instance = candidates.length === 1 ? candidates[0]! : undefined;
	if (!instance || !instance.hasAttribute('Master')) return undefined;
	const shapes = children(containers[0], 'Shape');
	if (isGroupInstance(instance)) return besides(await groupScope(instance, template, code), shapes);
	const target = await instanceTarget(root, shapeId, template, code);
	return target && besides(singleScope(instanceSheet(target.instance, target.template)), shapes);
}

/** Lets formulas written on the page read the values that the other shapes on it hold themselves. */
const besides = (scope: InstanceScope, shapes: readonly Element[]): InstanceScope => ({
	...scope,
	resolve(from, name, shapeId, local) {
		const own = scope.resolve(from, name, shapeId, local);
		if (own || !local || shapeId === undefined) return own;
		const shape = shapes.find((item) => attribute(item, 'ID') === shapeId);
		if (!shape || shape === scope.root.instance) return undefined;
		const cell = children(shape, 'Cell').find(
			(item) => attribute(item, 'N')?.toLowerCase() === name.toLowerCase(),
		);
		if (!cell?.hasAttribute('V')) return undefined;
		return {
			names: [name.toLowerCase()],
			name: attribute(cell, 'N')!,
			relative: false,
			local: cell,
		};
	},
});
