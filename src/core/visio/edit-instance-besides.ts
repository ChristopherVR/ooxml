import type { InstanceScope } from './edit-instance-scope';
import {
	effectiveFormula,
	effectiveNode,
	instanceSheet,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import type { MasterTemplate } from './edit-text-instance';
import { sheetsNamed } from './formula-unnamed-reads';
import { VisioPackageError } from './package-common';
import { attribute } from './sheet';

/** The master shape that stands behind a shape of the page, also one inside a stencil group. */
async function masterOf(shape: Element, template: MasterTemplate): Promise<Element | undefined> {
	const part = attribute(shape, 'MasterShape');
	let holder: Element | null = shape;
	while (holder?.localName === 'Shape' && !holder.hasAttribute('Master'))
		holder = (holder.parentNode?.parentNode ?? null) as Element | null;
	const master = holder?.localName === 'Shape' ? attribute(holder, 'Master') : undefined;
	if (master === undefined || (holder !== shape && part === undefined)) return undefined;
	try {
		return await (holder === shape ? template(master) : template(master, part));
	} catch (error) {
		// What the page holds of the shape can still be read.
		if (error instanceof VisioPackageError && !error.code.startsWith('LIMIT_')) return undefined;
		throw error;
	}
}

/**
 * Lets the formulas that `scope` writes on the page read the other shapes on it, as they are saved:
 * `Sheet.1!Width`, `Sheet.1!User.Gap`. What follows the edit on those shapes, and from there on
 * this one, is the work of `edit-follow.ts`.
 */
export async function besides<T extends InstanceScope>(
	scope: T,
	root: Element,
	template: MasterTemplate,
): Promise<T> {
	const named = new Set<string>();
	for (const cell of scope.cells) {
		const own = attribute(cell.local, 'F');
		if (own === undefined || own === 'Inh') continue;
		for (const id of sheetsNamed(effectiveFormula(cell) ?? '')) named.add(id);
	}
	for (const { instance } of scope.sheets) named.delete(attribute(instance, 'ID') ?? '');
	if (!named.size) return scope;
	const sheets = new Map<string, InstanceSheet>();
	for (const shape of Array.from(root.getElementsByTagName('Shape'))) {
		const id = attribute(shape, 'ID') ?? '';
		if (!named.has(id) || sheets.has(id)) continue;
		const base =
			(await masterOf(shape, template)) ??
			shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Shape');
		try {
			sheets.set(id, instanceSheet(shape, base, { group: true, picture: true }));
		} catch (error) {
			if (!(error instanceof VisioPackageError)) throw error;
		}
	}
	const owners = new Map<InstanceCell, InstanceSheet>();
	for (const sheet of sheets.values()) for (const cell of sheet.cells) owners.set(cell, sheet);
	return {
		...scope,
		resolve(from, name, shapeId, local) {
			const other = owners.get(from);
			const own = other ? undefined : scope.resolve(from, name, shapeId, local);
			if (own) return own;
			const sheet = shapeId === undefined ? other : local ? sheets.get(shapeId) : undefined;
			const cell = sheet?.byName.get(name.toLowerCase());
			return cell && effectiveNode(cell)?.hasAttribute('V') ? cell : undefined;
		},
	};
}
