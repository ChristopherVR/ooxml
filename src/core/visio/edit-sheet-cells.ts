import { besides } from './edit-instance-besides';
import { instanceScope, singleScope, type InstanceScope } from './edit-instance-scope';
import { effectiveNode, instanceSheet, type InstanceCell } from './edit-instance-sheet';
import type { MasterTemplate } from './edit-text-instance';
import type { PlainSheetCell } from './edit-sheet-cell-text';
import { visioFormulaCachedValue, type VisioFormulaValue } from './formula';
import { fail } from './package-common';
import { attribute, children } from './sheet';

/**
 * The sheet an edit of one cell reaches: a stencil instance over its master, or a plain local
 * shape over an empty master. A local group or picture is refused unless `own` gives its scope.
 */
export async function sheetScope(
	root: Element,
	shapeId: string,
	template: MasterTemplate,
	own?: (shape: Element) => InstanceScope,
): Promise<InstanceScope> {
	const containers = children(root, 'Shapes');
	const candidates =
		containers.length === 1
			? children(containers[0], 'Shape').filter((shape) => attribute(shape, 'ID') === shapeId)
			: [];
	if (candidates.length !== 1)
		fail('EDIT_TARGET_NOT_FOUND', 'A unique top-level shape is required.');
	const shape = candidates[0]!;
	if (shape.hasAttribute('Master')) {
		const scope = await instanceScope(root, shapeId, template);
		if (!scope) fail('EDIT_TARGET_NOT_FOUND', 'A unique top-level stencil shape is required.');
		return besides(scope!, root, template);
	}
	if (shape.hasAttribute('MasterShape'))
		fail('UNSUPPORTED_INSTANCE_EDIT', 'Shapes inside a stencil instance cannot be changed here.');
	const scope =
		own && ['Group', 'Foreign'].includes(attribute(shape, 'Type') ?? '')
			? own(shape)
			: singleScope(
					instanceSheet(shape, shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Shape')),
				);
	return besides(scope, root, template);
}

/** The cached number of a cell, or a refusal that names it. */
export function cachedCellNumber(cell: InstanceCell | undefined, what: string): number {
	const node = cell && effectiveNode(cell);
	if (!node || node.hasAttribute('E'))
		fail('UNSUPPORTED_INSTANCE_EDIT', `${what} has no usable value.`);
	try {
		return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
	} catch {
		return fail('UNSUPPORTED_INSTANCE_EDIT', `${what} is not a number.`);
	}
}

export interface SheetCellWrite {
	cell: InstanceCell;
	value: number;
	/** The formula to store with the value; absent stores a plain value (no F attribute). */
	formula?: string;
	/** The unit the cell takes with the value; one that is `undefined` takes away what it has. */
	unit?: string | undefined;
	/** The value has a unit that is not saved with it, so no text can show it. */
	hidden?: boolean;
	/** Text, a colour or a command, stored instead of `value`. */
	plain?: PlainSheetCell;
}

const LENGTH =
	/^(width|height|(loc)?pin[xy]|geometry\d+\.[a-f]?[xy]?\d+|controls\..+|connections\..+)$/;
/** Whether an untagged number in the cell named `reference` is a length. */
export const isLengthReference = (reference: string): boolean =>
	LENGTH.test(reference.toLowerCase());

/** The cached value a formula in `from` reads, or nothing when this editor cannot read it. */
export function readScopeCell(
	scope: InstanceScope,
	from: InstanceCell,
	reference: { cell: string; shapeId?: string },
	/** The formula was written on the page, so it names page shape IDs. */
	local = false,
): VisioFormulaValue | undefined {
	if (reference.shapeId === undefined && /^(true|false)$/i.test(reference.cell))
		return { value: Number(reference.cell.toLowerCase() === 'true'), unit: 'scalar' };
	const cell = scope.resolve(from, reference.cell, reference.shapeId, local);
	const node = cell && effectiveNode(cell);
	if (!cell || !node || node.hasAttribute('E')) return undefined;
	const value = visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U'));
	return value.unit === 'scalar' && isLengthReference(reference.cell)
		? { ...value, unit: 'length' }
		: value;
}
