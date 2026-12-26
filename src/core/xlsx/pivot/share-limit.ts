// How large a PivotTable a collaboration room carries. A shared PivotTable travels whole (its
// definition with the cached source fields and records), so one with a large cache is kept on
// the peer that has it: it is saved and edited there as before, but only while not shared.
import type { PivotTable } from '../model-pivots';
import { dateFilterPairs } from './date-filters';

/** The largest shared PivotTable, measured as the JSON characters of its definition and cache. */
export const MAX_SHARED_PIVOT_CHARS = 4 * 1024 * 1024;

/** The shared form of a PivotTable: everything but what names the local package's parts. */
export function sharedPivotForm(pivot: PivotTable): Record<string, unknown> {
	const { partName: _part, cacheId: _cache, ...rest } = pivot;
	return JSON.parse(JSON.stringify(rest)) as Record<string, unknown>;
}

const sizes = new WeakMap<PivotTable, number>();

/** The JSON characters the shared form of `pivot` takes (cached per PivotTable object). */
export function sharedPivotSize(pivot: PivotTable): number {
	let size = sizes.get(pivot);
	if (size === undefined) {
		const { partName: _part, cacheId: _cache, ...rest } = pivot;
		size = JSON.stringify(rest).length;
		sizes.set(pivot, size);
	}
	return size;
}

/**
 * Why `pivot` stays on its own peer. Releases before the one that reads a timeline and a date filter
 * on one field cannot save a workbook that holds such a PivotTable, so it never enters a room. Nor
 * does one with formats of its own or texts for errors and empty cells: earlier releases would write
 * the indexes of its formats as they were, and the formats are numbers in the styles of one file.
 */
export const pivotUnsharedReason = (
	pivot: PivotTable,
): 'dateFilters' | 'formats' | 'size' | undefined => {
	if (dateFilterPairs(pivot).length) return 'dateFilters';
	if (pivot.cellTexts || pivot.formats?.length || pivot.conditionalFormats?.length)
		return 'formats';
	return sharedPivotSize(pivot) > MAX_SHARED_PIVOT_CHARS ? 'size' : undefined;
};

const UNSHARED = {
	size: 'This PivotTable is too large to share. Stop sharing to edit it.',
	dateFilters:
		'This PivotTable has a timeline and a date filter on one field, so it is not shared. Stop sharing to edit it.',
	formats:
		'This PivotTable has its own formats or texts for errors and empty cells, so it is not shared. Stop sharing to edit it.',
} as const;

/** What to tell someone who edits `pivot` in a room; undefined when it is shared. */
export function pivotUnsharedMessage(pivot: PivotTable): string | undefined {
	const reason = pivotUnsharedReason(pivot);
	return reason && UNSHARED[reason];
}

/** Whether `pivot` can be shared in a collaboration room. */
export const pivotShareable = (pivot: PivotTable): boolean =>
	pivotUnsharedReason(pivot) === undefined;
