import { executableCellFormula } from './cell-formula';
import { internalConnectors } from './edit-instance-connectors';
import { followConnectors } from './edit-instance-geometry';
import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	storedSheetsOf,
} from './edit-instance-checks';
import {
	assertOverridable,
	cacheText,
	recalculateInstanceCaches,
	type InstanceCacheWrite,
} from './edit-instance-recalculate';
import { instanceScope, singleScope, type InstanceScope } from './edit-instance-scope';
import {
	effectiveNode,
	instanceSheet,
	writeInstanceCell,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import type { MasterTemplate } from './edit-text-instance';
import type { PlainSheetCell } from './edit-sheet-cell-text';
import { visioFormulaCachedValue, type VisioFormulaValue } from './formula';
import type { VisioPlainValue } from './formula-plain';
import { fail } from './package-common';
import { attribute, children } from './sheet';

const format = (value: number) => String(Object.is(value, -0) ? 0 : value);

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
		return scope!;
	}
	if (shape.hasAttribute('MasterShape'))
		fail('UNSUPPORTED_INSTANCE_EDIT', 'Shapes inside a stencil instance cannot be changed here.');
	if (own && ['Group', 'Foreign'].includes(attribute(shape, 'Type') ?? '')) return own(shape);
	return singleScope(
		instanceSheet(shape, shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Shape')),
	);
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

const DATA = new Set(['User', 'Property', 'Actions', 'ActionTag', 'Hyperlink', 'Scratch']);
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

/** Store the value on the sheet itself, over what it inherits. */
export function writePlainSheetCell(
	sheet: InstanceSheet,
	cell: InstanceCell,
	plain: PlainSheetCell,
): void {
	const node = writeInstanceCell(sheet, cell, plain.value);
	if (plain.unit) node.setAttribute('U', plain.unit);
	else node.removeAttribute('U');
	if (plain.formula) node.setAttribute('F', plain.formula);
}

/**
 * Write cells of a shape the way Visio saves them (local values on the instance), recalculate the
 * caches that follow them, refuse what depends on them elsewhere on the page, and let glued
 * connectors follow. Returns the pages that changed.
 */
export function commitSheetCells(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	shapeId: string,
	/** `top`: the group on the page that holds the shape, when it is a member. */
	scope: InstanceScope & { top?: InstanceSheet },
	writes: readonly SheetCellWrite[],
	check: () => void,
	/** Told what changed when a formula of another shape on the page reads it; without it that refuses. */
	followed?: (changed: Map<string, Set<string>>) => void,
): readonly string[] {
	const root = roots.get(pageId)!;
	const sheet = scope.top ?? scope.root;
	const topId = scope.top ? (attribute(sheet.instance, 'ID') ?? shapeId) : shapeId;
	for (const write of writes)
		assertOverridable(
			write.cell,
			write.cell.names[0] ?? 'The cell',
			write.plain?.formula ?? write.formula,
		);
	const overrides = new Map<InstanceCell, number>();
	const plains = new Map<InstanceCell, VisioPlainValue>();
	const units = new Map<InstanceCell, string | undefined>();
	for (const write of writes) {
		const { cell, plain, value } = write;
		if (plain?.kind) plains.set(cell, { kind: plain.kind, value: plain.value });
		else {
			overrides.set(cell, plain ? Number(plain.value) : value);
			if ('unit' in write && DATA.has(cell.section?.name ?? ''))
				units.set(cell, write.hidden ? '?' : write.unit);
		}
	}
	const { writes: caches } = recalculateInstanceCaches(
		scope,
		overrides,
		check,
		undefined,
		undefined,
		false,
		plains,
		units,
	);
	const changed = new Map<string, Set<string>>();
	const touch = (owner: typeof sheet, names: readonly string[]) => {
		const id = attribute(owner.instance, 'ID') ?? '';
		const set = changed.get(id) ?? new Set<string>();
		for (const name of names) set.add(name.toLowerCase());
		changed.set(id, set);
	};
	for (const write of writes)
		touch(write.plain ? scope.root : scope.owner(write.cell), write.cell.names);
	for (const cache of caches) touch(cache.sheet, cache.cell.names);
	// The page sheet of this page and the document sheet may read the shape too.
	assertNoPageDependents(
		root,
		sheet.instance,
		changed,
		check,
		storedSheetsOf(roots, pageId),
		followed && (() => followed(changed)),
	);
	assertNoCrossPageReaders(roots, pageId, changed, check);
	for (const write of writes) {
		if (write.plain) {
			writePlainSheetCell(scope.root, write.cell, write.plain);
			continue;
		}
		const created = !write.cell.local;
		const node = writeInstanceCell(scope.owner(write.cell), write.cell, format(write.value));
		// Visio leaves the unit off a cell it creates on the instance.
		if (created) node.removeAttribute('U');
		if (write.unit) node.setAttribute('U', write.unit);
		else if ('unit' in write) node.removeAttribute('U');
		if (write.formula) node.setAttribute('F', write.formula);
	}
	for (const cache of caches) {
		check();
		const own = cache.cell.local;
		if (own && executableCellFormula(attribute(own, 'F'))) {
			own.setAttribute('V', cacheText(cache));
			own.removeAttribute('E');
		} else
			// Unlike a resize, a moved handle leaves the unit tag of a refreshed cache as the master has it.
			writeInstanceCell(cache.sheet, cache.cell, cacheText(cache), { formula: 'Inh' });
	}
	const drawn = ({ cell, plain }: Pick<InstanceCacheWrite, 'cell' | 'plain'>) =>
		plain === undefined && !DATA.has(cell.section?.name ?? '');
	// Words, colours and data move nothing.
	if (writes.every(({ plain }) => plain) && !caches.some(drawn)) return [pageId];
	// Lines glued inside a group stay with it unless its size, or a cell of theirs, has changed.
	const internal = internalConnectors(root, scope).ids;
	const sized = ['width', 'height'].some((name) => changed.get(topId)?.has(name));
	const kept = sized || [...internal].some((id) => changed.has(id)) ? undefined : internal;
	return [...new Set([pageId, ...followConnectors(roots, pageId, topId, check, kept)])];
}
