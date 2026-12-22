// Kept free of the pivot engine: the collaboration entry loads this module.
import type { PivotTable, SlicerCache, TimelineCache, Workbook, Worksheet } from '../model';

/** One PivotTable a slicer filters, resolved from its `tabId` and name. */
export interface SlicerPivotTarget {
	sheet: Worksheet;
	sheetIndex: number;
	pivot: PivotTable;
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

/**
 * Every PivotTable a pivot slicer is connected to (Report Connections), in the cache's order.
 * Connections whose PivotTable is gone are left out.
 */
export function slicerPivotTargets(
	workbook: Workbook,
	cache: SlicerCache | TimelineCache,
): SlicerPivotTarget[] {
	if (!('source' in cache)) return cache.pivots.flatMap((ref) => pivotByRef(workbook, ref) ?? []);
	if (cache.source.kind !== 'pivot') return [];
	return cache.source.pivots.flatMap((ref) => pivotByRef(workbook, ref) ?? []);
}
