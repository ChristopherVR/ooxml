import type { PivotItemFilter, PivotTable, SlicerCache, Workbook, Worksheet } from '../model';
import { pivotItems, pivotValueKey } from '../pivot/data';
import { hiddenItemKeys } from '../pivot/item-filters';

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
export function slicerPivotTargets(workbook: Workbook, cache: SlicerCache): SlicerPivotTarget[] {
	if (cache.source.kind !== 'pivot') return [];
	return cache.source.pivots.flatMap((ref) => pivotByRef(workbook, ref) ?? []);
}

/**
 * The PivotTables a slicer can be connected to: every report built on the pivot cache the
 * slicer filters (the same `x14:pivotCacheDefinition/@pivotCacheId`, cache and source), as
 * Excel's Report Connections dialog lists them. A report that shows the field as its report
 * filter is left out: a slicer and a report filter cannot filter the same field.
 */
export function connectablePivots(workbook: Workbook, cache: SlicerCache): SlicerPivotTarget[] {
	const source = cache.source;
	if (source.kind !== 'pivot') return [];
	const anchor = slicerPivotTargets(workbook, cache)[0]?.pivot;
	const found: SlicerPivotTarget[] = [];
	workbook.sheets.forEach((sheet, sheetIndex) => {
		for (const pivot of sheet.pivotTables ?? [])
			if (
				pivot.slicerCacheId === source.pivotCacheId &&
				(!anchor || (pivot.cacheId === anchor.cacheId && pivot.source === anchor.source)) &&
				pivot.fields.includes(cache.sourceName) &&
				pivot.pageFilter?.field !== cache.sourceName
			)
				found.push({ sheet, sheetIndex, pivot });
	});
	// By sheet, then by name, as the Report Connections list reads.
	return found.sort(
		(a, b) => a.sheetIndex - b.sheetIndex || a.pivot.name.localeCompare(b.pivot.name),
	);
}

/** Whether every connected PivotTable hides the same items of the slicer's field. */
export function slicerSelectionsAgree(
	pivots: readonly Pick<PivotTable, 'itemFilters'>[],
	field: string,
): boolean {
	const keys = pivots.map((pivot) => JSON.stringify([...hiddenItemKeys(pivot, field)].sort()));
	return keys.every((key) => key === keys[0]);
}

/**
 * The item filters of `pivot` with `field` hiding the items whose keys are in `hidden` (none:
 * the field's filter is cleared), as a slicer selection sets them.
 */
export function itemFiltersHiding(
	pivot: PivotTable,
	field: string,
	hidden: ReadonlySet<string>,
): PivotItemFilter[] | undefined {
	const values = pivotItems(pivot, field).filter((value) => hidden.has(pivotValueKey(value)));
	const others = (pivot.itemFilters ?? []).filter((entry) => entry.field !== field);
	const next = values.length ? [...others, { field, hidden: values }] : others;
	return next.length ? next : undefined;
}
