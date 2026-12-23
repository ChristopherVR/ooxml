import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	storedSheetsOf,
} from './edit-instance-checks';
import { assertOverridable } from './edit-instance-recalculate';
import {
	effectiveFormula,
	effectiveNode,
	writeInstanceCell,
	type InstanceCell,
} from './edit-instance-sheet';
import type { VisioShapeNameEdit, VisioShapeProtectionEdit } from './edit-shape-design';
import { commitSheetCells } from './edit-sheet-cells';
import { memberScope } from './edit-sheet-member';
import { effectiveShapeCell } from './edit-style-admission';
import type { MasterTemplate } from './edit-text-instance';
import { textTarget, type TextTarget } from './edit-text-target';
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';
import { VISIO_LOCK_CELLS, VISIO_LOCKS } from './shape-locks';

const CATEGORIES = ['LineStyle', 'FillStyle', 'TextStyle'] as const;

/** The master shape behind the target; a group of a many-shape master has none of its own. */
async function masterShape(
	template: MasterTemplate,
	target: TextTarget,
): Promise<Element | undefined> {
	if (target.masterId === undefined) return undefined;
	try {
		return await template(target.masterId, target.masterShapeId);
	} catch (error) {
		if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_TEXT_EDIT')
			return undefined;
		throw error;
	}
}

const named = (shape: Element | undefined, name: string) =>
	shape && children(shape, 'Cell').find((cell) => attribute(cell, 'N') === name);

/** Whether the cell locks: any number but 0. An error or text cannot be read as a lock. */
function isSet(node: Element | undefined, name: string): boolean {
	if (!node) return false;
	const value = Number(attribute(node, 'V') || '0');
	if (node.hasAttribute('E') || !Number.isFinite(value))
		fail('EDIT_PROTECTED_CELL', `${name} has no usable value.`);
	return value !== 0;
}

/**
 * Set or clear locks of the Protection section on the shape itself, over its master and styles. A
 * lock its own formula works out is refused, and so is one that a formula reads which cannot be
 * recalculated. Returns the pages that changed.
 */
export async function applyShapeProtection(
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: VisioShapeProtectionEdit,
	template: MasterTemplate,
	check: () => void,
): Promise<readonly string[]> {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const target = textTarget(root, edit.shapeId, check);
	const base = await masterShape(template, target);
	const writes: { cell: InstanceCell; name: string; value: 0 | 1 }[] = [];
	for (const lock of VISIO_LOCKS) {
		const wanted = edit.locks[lock];
		if (wanted === undefined) continue;
		const name = VISIO_LOCK_CELLS[lock];
		const local = named(target.node, name);
		let inherited = named(base, name);
		if (!local && !inherited)
			for (const category of CATEGORIES) {
				const style = effectiveShapeCell(target.node, document, name, category);
				if (style && (!inherited || isSet(style, name))) inherited = style;
			}
		const cell: InstanceCell = {
			names: [name.toLowerCase()],
			name,
			relative: false,
			...(local ? { local } : {}),
			...(inherited ? { inherited } : {}),
		};
		if (isSet(effectiveNode(cell), name) === wanted) continue;
		assertOverridable(cell, name);
		if (effectiveFormula(cell))
			fail('EDIT_PROTECTED_CELL', `${name} is worked out by a formula and cannot be set here.`);
		writes.push({ cell, name, value: wanted ? 1 : 0 });
	}
	if (!writes.length) return [];
	let top = target.node;
	for (let node = top.parentNode; node && node !== root; node = node.parentNode)
		if ((node as Element).localName === 'Shape') top = node as Element;
	const reads = new RegExp(`\\b(?:${writes.map(({ name }) => name).join('|')})\\b`, 'i');
	const whole =
		target.masterId === undefined
			? undefined
			: await masterShape(template, { node: top, masterId: target.masterId });
	const isRead = [top, whole, base].some((shape) =>
		Array.from(shape?.getElementsByTagName('*') ?? []).some((node) => {
			check();
			return reads.test(attribute(node, 'F') ?? '');
		}),
	);
	if (isRead) {
		// What reads the lock (a check mark of a menu, a handle that hides) is recalculated with it.
		for (const { cell, value } of writes)
			if (!cell.local) writeInstanceCell({ instance: target.node }, cell, String(1 - value));
		const scope = await memberScope(root, edit.shapeId, template, check);
		return commitSheetCells(
			roots,
			edit.pageId,
			edit.shapeId,
			scope,
			writes.map(({ cell, value }) => ({ cell: scope.root.byName.get(cell.names[0]!)!, value })),
			check,
		);
	}
	const changed = new Map([[edit.shapeId, new Set(writes.map(({ cell }) => cell.names[0]!))]]);
	assertNoPageDependents(root, top, changed, check, storedSheetsOf(roots, edit.pageId));
	assertNoCrossPageReaders(roots, edit.pageId, changed, check);
	for (const { cell, value } of writes)
		writeInstanceCell({ instance: target.node }, cell, String(value));
	return [edit.pageId];
}

const SHEET_NAME = /^sheet\.\d+$/i;
/** The shape a link names: `Page-1/Pump`. */
const linkedShape = (subAddress: string) =>
	subAddress.includes('/')
		? subAddress.slice(subAddress.lastIndexOf('/') + 1).toLowerCase()
		: undefined;

/**
 * Rename one shape. As Visio saves it, the universal name follows until it was given on its own;
 * formulas name shapes by their id, so none changes. A name that is taken on the page is refused,
 * and so is a rename that would leave a link to the shape behind. Returns whether the name changed.
 */
export function applyShapeName(
	roots: ReadonlyMap<string, Element>,
	edit: VisioShapeNameEdit,
	check: () => void,
): boolean {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const { node } = textTarget(root, edit.shapeId, check);
	const { name } = edit;
	const old = attribute(node, 'Name') ?? attribute(node, 'NameU');
	if (old === name || (old === undefined && name === `Sheet.${edit.shapeId}`)) return false;
	if (SHEET_NAME.test(name) && name.toLowerCase() !== `sheet.${edit.shapeId}`)
		fail('INVALID_EDIT', 'This is the name Visio gives to another shape.');
	const custom = ['1', 'true'].includes(attribute(node, 'IsCustomNameU') ?? '');
	const taken = name.toLowerCase();
	for (const other of Array.from(root.getElementsByTagName('Shape'))) {
		check();
		if (other === node) continue;
		if (['Name', 'NameU'].some((key) => attribute(other, key)?.toLowerCase() === taken))
			fail('EDIT_DUPLICATE_SHAPE_NAME', 'Another shape on the page has this name.');
	}
	// `Sheet.5` names the shape by its id, whatever it is called.
	const names = [old, attribute(node, 'NameU')].flatMap((item) =>
		!item || SHEET_NAME.test(item) ? [] : [item.toLowerCase()],
	);
	for (const page of roots.values())
		for (const cell of Array.from(page.getElementsByTagName('Cell'))) {
			check();
			const formula = attribute(cell, 'F')?.toLowerCase();
			if (
				(attribute(cell, 'N') === 'SubAddress' &&
					names.includes(linkedShape(attribute(cell, 'V') ?? '') ?? '')) ||
				(formula?.includes('!') && names.some((item) => formula.includes(`${item}!`)))
			)
				fail(
					'EDIT_UNSUPPORTED_DEPENDENCY',
					'A link or a formula names this shape; change that first.',
				);
		}
	node.setAttribute('Name', name);
	node.setAttribute('IsCustomName', '1');
	if (!custom) {
		node.setAttribute('NameU', name);
		node.setAttribute('IsCustomNameU', '1');
	}
	return true;
}
