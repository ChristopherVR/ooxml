// Kept free of the pivot engine: the collaboration entry loads this module.
import type { PivotTable, SlicerCache, Table, TimelineCache, Workbook, Worksheet } from '../model';

/** One PivotTable a slicer filters, resolved from its `tabId` and name. */
export interface SlicerPivotTarget {
	sheet: Worksheet;
	sheetIndex: number;
	pivot: PivotTable;
}

/** Gives each column without an id (one inserted into the table, say) the next number not in use. */
export function numberColumns({ columns }: Table): void {
	let next = Math.max(0, ...columns.map(({ sourceId }) => sourceId ?? 0)) + 1;
	for (const column of columns) column.sourceId ??= next++;
}

/** Finds the PivotTable a slicer or timeline cache names by sheet id (`tabId`) and name. */
export function pivotByRef(
	workbook: Workbook,
	ref: { tabId: number; name: string },
): SlicerPivotTarget | undefined {
	const sheetIndex = workbook.sheets.findIndex((sheet) => sheet.sheetId === ref.tabId);
	const sheet = workbook.sheets[sheetIndex];
	const pivot = sheet?.pivotTables?.find((entry) => entry.name === ref.name);
	return sheet && pivot ? { sheet, sheetIndex, pivot } : undefined;
}

/** Finds what {@link pivotByRef} does, for many references. */
function pivotIndex(
	workbook: Workbook,
): (ref: { tabId: number; name: string }) => SlicerPivotTarget | undefined {
	const known = new Map<number, Map<string, SlicerPivotTarget>>();
	workbook.sheets.forEach((sheet, sheetIndex) => {
		if (known.has(sheet.sheetId)) return;
		const names = new Map<string, SlicerPivotTarget>();
		for (const pivot of sheet.pivotTables ?? [])
			if (!names.has(pivot.name)) names.set(pivot.name, { sheet, sheetIndex, pivot });
		known.set(sheet.sheetId, names);
	});
	return (ref) => known.get(ref.tabId)?.get(ref.name);
}

/**
 * Every PivotTable a pivot slicer is connected to (Report Connections), in the cache's order.
 * Connections whose PivotTable is gone are left out.
 */
export function slicerPivotTargets(
	workbook: Workbook,
	cache: SlicerCache | TimelineCache,
): SlicerPivotTarget[] {
	const { pivots } =
		'source' in cache ? (cache.source.kind === 'pivot' ? cache.source : { pivots: [] }) : cache;
	const find = pivots.length > 8 ? pivotIndex(workbook) : pivotByRef.bind(undefined, workbook);
	return pivots.flatMap((ref) => find(ref) ?? []);
}
