// Kept free of the pivot engine: the collaboration entry loads this module.
import type { PivotTable } from '../model';

/** What a pivot cache is written from, besides its source: reports that differ here cannot share one. */
export const cacheData = (pivot: PivotTable): string =>
	JSON.stringify(
		[
			pivot.fields,
			pivot.records,
			pivot.dateFields ?? [],
			pivot.dateFormats ?? [],
			pivot.dateGroups ?? [],
			pivot.fieldGroups ?? [],
			pivot.calculatedField,
			pivot.formulaFields ?? [],
			pivot.calculatedItems ?? [],
		],
		// The order of an object's keys can differ after it travelled.
		(_key, value: unknown) =>
			value && typeof value === 'object' && !Array.isArray(value)
				? Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1))
				: value,
	);

/**
 * Whether a report from the room is still on the pivot cache of the local one of its name: the
 * source can be renamed or moved, but a report that reuses the name of a deleted one is another.
 */
export const keepsCache = (local: PivotTable, next: PivotTable): boolean =>
	local.source === next.source ||
	(next.slicerCacheId !== undefined && next.slicerCacheId === local.slicerCacheId) ||
	cacheData(local) === cacheData(next);
