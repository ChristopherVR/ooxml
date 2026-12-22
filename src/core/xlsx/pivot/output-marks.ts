// What a merge left of a PivotTable's output, by worksheet and report. Kept free of the pivot
// engine: the collaboration entry loads this module, and so can a separate bundle.
import { sharedWeakMap } from '../../opc/shared-state';
import { type CellRange, parseAddress, rangeContains } from '../address';
import { forEachCellInRange } from '../cells';
import type { Cell, PivotTable, Workbook, Worksheet } from '../model';

const mixed = sharedWeakMap<PivotTable, true>('xlsx.mixedPivots.v1');
const redrawn = sharedWeakMap<PivotTable, true>('xlsx.redrawnPivots.v1');
const fills = sharedWeakMap<Worksheet, Map<string, Cell>>('xlsx.pivotFills.v1');

/** What to tell someone about a report `pivotOutputMixed` names. */
export const PIVOT_MIXED_MESSAGE =
	'People changed this PivotTable at the same time and some cells do not match its layout. Copy anything you need from it, then refresh it before you save.';

/** Whether the last shared change left cells in `pivot` that its definition does not give. */
export const pivotOutputMixed = (pivot: PivotTable): boolean => mixed.has(pivot);

export function markPivotOutput(pivot: PivotTable, isMixed: boolean): void {
	if (isMixed) mixed.set(pivot, true);
	else mixed.delete(pivot);
	// An edit from before this peer joined a room says nothing about the cells drawn now.
	redrawn.delete(pivot);
}

/**
 * Cells of a report that are empty in the room and that this peer drew itself, by A1 address. They
 * are never sent: a value nobody typed could win over one somebody types there at the same moment.
 */
export function pivotFills(sheet: Worksheet): Map<string, Cell> {
	let map = fills.get(sheet);
	if (!map) fills.set(sheet, (map = new Map()));
	return map;
}

/** Whether `cell` still is what was drawn at `address`; an edit that failed puts back a copy. */
export function isPivotFill(sheet: Worksheet, address: string, cell: Cell | undefined): boolean {
	const fill = fills.get(sheet)?.get(address);
	return (
		!!fill &&
		!!cell &&
		cell.formula === undefined &&
		cell.value === fill.value &&
		cell.styleId === fill.styleId
	);
}

/** Notes that an edit wrote every cell of `pivot`; it counts once the edit succeeded. */
export const notePivotDrawn = (pivot: PivotTable): void => void redrawn.set(pivot, true);

/**
 * After an edit here: forgets the cells no report covers any more, where people can type again, and
 * those of a report the edit drew, which are now somebody's change and are sent like any other.
 */
export function trimPivotFills(workbook: Workbook): void {
	for (const sheet of workbook.sheets) {
		const map = fills.get(sheet);
		for (const address of map?.keys() ?? []) {
			const at = parseAddress(address);
			const cover = sheet.pivotTables?.find(({ location }) => at && rangeContains(location, at));
			if (!cover || redrawn.has(cover)) map?.delete(address);
		}
		for (const pivot of sheet.pivotTables ?? []) redrawn.delete(pivot);
	}
}

/** How many cells of a range have a value. */
export function filledCells(sheet: Worksheet, range: CellRange): number {
	let count = 0;
	forEachCellInRange(sheet, range, (cell) => {
		if (cell.value !== null) count++;
	});
	return count;
}
