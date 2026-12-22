import type { PivotTable, Workbook } from '../model';
import { pivotHasSlicers } from '../slicer/book';

const groupKey = (pivot: PivotTable) =>
	pivot.cacheId === undefined ? undefined : `${pivot.cacheId}\u0000${pivot.source}`;

/**
 * Reports that shared a pivot cache when loaded are rewritten together: one rewritten report and
 * one carried verbatim would otherwise split the cache, and both halves would claim the slicer
 * identity (`x14:pivotCacheDefinition/@pivotCacheId`) of the one the slicers connect to. A report
 * without a part is written anew too: a co-author undid its deletion, say.
 */
export function addCacheSiblings(workbook: Workbook, rewrite: Set<PivotTable>): void {
	const groups = new Map<string, PivotTable[]>();
	for (const sheet of workbook.sheets)
		for (const pivot of sheet.pivotTables ?? []) {
			const key = groupKey(pivot);
			if (key === undefined) continue;
			groups.set(key, [...(groups.get(key) ?? []), pivot]);
		}
	for (const members of groups.values())
		if (
			members.length > 1 &&
			members.some((pivot) => !pivot.partName || pivot.dirty || rewrite.has(pivot))
		)
			for (const pivot of members) rewrite.add(pivot);
}

/**
 * The slicer identities a save changes: when a shared cache is written as two (an edit split it, or
 * a co-author's refresh reached only one report), only one half keeps the identity, so that it stays
 * unique. Another half gets one of its own if slicers or timelines filter it, else none (undefined).
 * `cacheOf` gives the written cache each report lands in.
 */
export function splitIdentities(
	workbook: Workbook,
	pivots: readonly PivotTable[],
	cacheOf: (pivot: PivotTable) => string,
): Map<PivotTable, number | undefined> {
	const byId = new Map<number, PivotTable[]>();
	for (const pivot of pivots)
		if (pivot.slicerCacheId !== undefined)
			byId.set(pivot.slicerCacheId, [...(byId.get(pivot.slicerCacheId) ?? []), pivot]);
	const used = [...(workbook.source?.preservedSlicerCacheIds ?? []), 1_000_000];
	for (const sheet of workbook.sheets)
		for (const pivot of sheet.pivotTables ?? []) used.push(pivot.slicerCacheId ?? 0);
	// A slicer or timeline can outlast the reports it filtered.
	for (const { source } of workbook.slicers?.caches ?? [])
		if ('pivotCacheId' in source) used.push(source.pivotCacheId);
	for (const { pivotCacheId } of workbook.slicers?.timelineCaches ?? []) used.push(pivotCacheId);
	const connected = (pivot: PivotTable) => {
		const sheet = workbook.sheets.find((entry) => entry.pivotTables?.includes(pivot));
		return !!sheet && pivotHasSlicers(workbook, sheet.sheetId, pivot.name);
	};
	const changed = new Map<PivotTable, number | undefined>();
	for (const members of byId.values()) {
		const filtered = new Set(members.filter(connected).map(cacheOf));
		// Unconnected everywhere: the first cache keeps it for slicers kept verbatim.
		const [kept = cacheOf(members[0]!), ...others] = filtered;
		const own = new Map(
			others.map((cache) => {
				used.push(freeId(used));
				return [cache, used.at(-1)] as const;
			}),
		);
		for (const pivot of members)
			if (cacheOf(pivot) !== kept) changed.set(pivot, own.get(cacheOf(pivot)));
	}
	return changed;
}

/** An unsigned 32-bit id no cache has. */
function freeId(used: readonly number[]): number {
	const taken = new Set(used);
	let id = 1_000_001;
	while (taken.has(id)) id++;
	return id;
}
