import type { PivotTable, Workbook } from '../model';
import { pivotCacheData, pivotCacheDefinitionXml } from '../pivot/cache-xml';
import { pivotHasSlicers } from '../slicer/book';

/**
 * The other PivotTables built on the same pivot cache as one (same cache identity and source):
 * refreshing a cache in Excel updates every report on it.
 */
export function pivotCacheSiblings(
	workbook: Workbook,
	s: number,
	name: string,
): [sheet: number, name: string][] {
	const pivot = workbook.sheets[s]?.pivotTables?.find((entry) => entry.name === name);
	if (pivot?.cacheId === undefined) return [];
	const siblings: [number, string][] = [];
	workbook.sheets.forEach((sheet, index) => {
		for (const other of sheet.pivotTables ?? [])
			if (other !== pivot && other.cacheId === pivot.cacheId && other.source === pivot.source)
				siblings.push([index, other.name]);
	});
	return siblings;
}

/** The sheets whose reports share `pivot`'s cache, `s` first (what a cache-wide change edits). */
export const pivotCacheSheets = (workbook: Workbook, s: number, name: string): number[] => [
	...new Set([s, ...pivotCacheSiblings(workbook, s, name).map(([sheet]) => sheet)]),
];

/**
 * The `x14:pivotCacheDefinition/@pivotCacheId` a new slicer or timeline on `pivot` uses. Excel
 * keeps it on the pivot cache, so every report sharing the cache gets the same one.
 */
export function ensureSlicerCacheId(workbook: Workbook, s: number, pivot: PivotTable): number {
	if (pivot.slicerCacheId !== undefined) return pivot.slicerCacheId;
	const id =
		Math.max(
			1_000_000,
			...workbook.sheets.flatMap((sheet) =>
				(sheet.pivotTables ?? []).map((p) => p.slicerCacheId ?? 0),
			),
		) + 1;
	for (const [sheet, name] of pivotCacheSiblings(workbook, s, pivot.name)) {
		const sibling = workbook.sheets[sheet]?.pivotTables?.find((entry) => entry.name === name);
		if (!sibling) continue;
		sibling.slicerCacheId = id;
		sibling.dirty = true;
	}
	pivot.slicerCacheId = id;
	pivot.dirty = true;
	return id;
}

/**
 * A change to what a pivot cache holds (calculated fields, groups) would split a shared cache in
 * two. When slicers or timelines are connected to reports on both sides, the two caches would
 * share one slicer identity, which Excel cannot open, so the change is refused.
 */
export function assertSharedCacheKept(
	workbook: Workbook,
	s: number,
	old: PivotTable,
	next: PivotTable,
): void {
	const siblings = pivotCacheSiblings(workbook, s, old.name);
	if (!siblings.length || old.slicerCacheId === undefined) return;
	const connected = (sheet: number, name: string) => {
		const id = workbook.sheets[sheet]?.sheetId;
		return id !== undefined && pivotHasSlicers(workbook, id, name);
	};
	// Only the edited report leaves the cache; the rest keep it together.
	if (!connected(s, old.name) || !siblings.some(([sheet, name]) => connected(sheet, name))) return;
	const definition = (pivot: PivotTable) =>
		pivotCacheDefinitionXml(pivot, workbook, pivotCacheData(pivot), 'rId1');
	if (definition(next) !== definition(old))
		throw new Error(
			'Disconnect the slicers shared with other PivotTables before changing calculated fields or groups.',
		);
}
