import { executableCellFormula } from './cell-formula';
import { lookedUp } from './edit-follow-members';
import { internalConnectors } from './edit-instance-connectors';
import { followConnectors } from './edit-instance-geometry';
import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	refusePageDependent,
	storedSheetsOf,
} from './edit-instance-checks';
import {
	assertOverridable,
	cacheText,
	recalculateInstanceCaches,
	type InstanceCacheWrite,
} from './edit-instance-recalculate';
import type { InstanceScope } from './edit-instance-scope';
import { writeInstanceCell, type InstanceCell, type InstanceSheet } from './edit-instance-sheet';
import type { PlainSheetCell } from './edit-sheet-cell-text';
import type { SheetCellWrite } from './edit-sheet-cells';
import type { MasterTemplate } from './edit-text-instance';
import type { VisioPlainValue } from './formula-plain';
import { attribute } from './sheet';

// Writing the cells that `edit-sheet-cells.ts` reads: control handles, shape actions, the ShapeSheet
// window and the Behavior dialog.

const format = (value: number) => String(Object.is(value, -0) ? 0 : value);

const DATA = new Set(['User', 'Property', 'Actions', 'ActionTag', 'Hyperlink', 'Scratch']);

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
	/**
	 * Told what changed, and whether a `Sheet.N!` formula of another shape on the page reads it;
	 * without it that refuses.
	 */
	followed?: (changed: Map<string, Set<string>>, read: boolean) => void,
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
	let read = false;
	// The page sheet of this page and the document sheet may read the shape too.
	assertNoPageDependents(
		root,
		sheet.instance,
		changed,
		check,
		storedSheetsOf(roots, pageId),
		followed && (() => (read = true)),
	);
	followed?.(changed, read);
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

/**
 * `commitSheetCells` for a command that works out no other shape: whatever reads a changed cell is
 * refused, also a lookup on a shape in this container or list.
 */
export async function commitOwnSheetCells(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	shapeId: string,
	scope: InstanceScope & { top?: InstanceSheet },
	writes: readonly SheetCellWrite[],
	check: () => void,
	template: MasterTemplate,
): Promise<readonly string[]> {
	let changed: Map<string, Set<string>> | undefined;
	const pages = commitSheetCells(roots, pageId, shapeId, scope, writes, check, (cells, read) => {
		if (read) refusePageDependent();
		changed = cells;
	});
	if (changed && (await lookedUp(roots.get(pageId)!, changed, template, check)))
		refusePageDependent();
	return pages;
}
