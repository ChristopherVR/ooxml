import type { PivotDateFilter, PivotTable } from '../model';

type DateFilters = Pick<PivotTable, 'dateFilter' | 'moreDateFilters'>;

/** Keep the first range in the original public slot when adding or removing timelines. */
export function pivotDateFilters(pivot: DateFilters): PivotDateFilter[] {
	return [...(pivot.dateFilter ? [pivot.dateFilter] : []), ...(pivot.moreDateFilters ?? [])];
}

/** Fields with both a timeline's range and a filter of their own. Only a file brings such a pair. */
export function dateFilterPairs(
	pivot: Pick<
		PivotTable,
		'dateFilter' | 'moreDateFilters' | 'condition' | 'moreConditions' | 'rowField'
	>,
): string[] {
	const ranges = new Set(pivotDateFilters(pivot).map((range) => range.field));
	if (!ranges.size) return [];
	return [...(pivot.condition ? [pivot.condition] : []), ...(pivot.moreConditions ?? [])]
		.map((condition) => condition.field ?? pivot.rowField)
		.filter((field) => ranges.has(field));
}

export function setPivotDateFilters(pivot: DateFilters, filters: readonly PivotDateFilter[]): void {
	if (filters[0]) pivot.dateFilter = filters[0];
	else delete pivot.dateFilter;
	if (filters.length > 1) pivot.moreDateFilters = filters.slice(1);
	else delete pivot.moreDateFilters;
}
