// Which slicers and timelines a save and reload keeps, in one place. The reader
// (`settleSlicers`) keeps a cache only when its target is an editable table column or an admitted
// PivotTable, and the writer only writes a slicer that has a frame. An edit that removes a table, a
// table column or a sheet checks the same rule, so it does not leave the live model holding a
// slicer that a reopen, a late joiner or a download does not have.
import type { SlicerCache, TimelineCache, Workbook } from '../model';
import { removeSlicers, removeTimelines } from './book';
import { slicerSelectionsAgree } from './connections';

/** `tabId:name` keys of the PivotTables a slicer or timeline cache connects to. */
export const pivotKey = (tabId: number, name: string): string => `${tabId}:${name}`;

function pivotAt(workbook: Workbook, tabId: number, name: string) {
	const sheet = workbook.sheets.find((entry) => entry.sheetId === tabId);
	const pivot = sheet?.pivotTables?.find((entry) => entry.name === name);
	return sheet && pivot ? { sheet, pivot } : undefined;
}

/** Whether the reader keeps this slicer cache: its table column or PivotTable field still works. */
export function slicerCacheKept(workbook: Workbook, cache: SlicerCache): boolean {
	if (cache.source.kind === 'table') {
		const { tableId, column } = cache.source;
		for (const sheet of workbook.sheets) {
			const table = sheet.tables.find((entry) => entry.id === tableId);
			if (table)
				return (
					table.headerRow &&
					!table.filterNotModeled &&
					table.columns.some((entry) => entry.sourceId === column)
				);
		}
		return false;
	}
	// Report Connections: every connected report is on the slicer's pivot cache, shows the
	// field outside its report filter and hides the same items (Excel keeps them in step).
	const { pivots, pivotCacheId } = cache.source;
	const found = pivots.map((p) => pivotAt(workbook, p.tabId, p.name));
	const first = found[0]?.pivot;
	if (!first || found.some((entry) => !entry)) return false;
	const targets = found as NonNullable<(typeof found)[number]>[];
	return (
		new Set(pivots.map((p) => pivotKey(p.tabId, p.name))).size === pivots.length &&
		targets.every(
			({ pivot }) =>
				pivot.slicerCacheId === pivotCacheId &&
				pivot.cacheId === first.cacheId &&
				pivot.source === first.source &&
				pivot.fields.includes(cache.sourceName) &&
				pivot.pageFilter?.field !== cache.sourceName,
		) &&
		slicerSelectionsAgree(
			targets.map(({ pivot }) => pivot),
			cache.sourceName,
		)
	);
}

/** Whether the reader keeps this timeline cache: its PivotTable is still there. */
export function timelineCacheKept(workbook: Workbook, cache: TimelineCache): boolean {
	const found = cache.pivots.map((p) => pivotAt(workbook, p.tabId, p.name));
	return found.length === 1 && !!found[0] && found[0].pivot.slicerCacheId === cache.pivotCacheId;
}

/** The slicers and timelines (by name) that a save and reload keeps. */
export interface KeptSlicers {
	slicers: ReadonlySet<string>;
	timelines: ReadonlySet<string>;
}

/** What a save and reload keeps now: modelled with a frame on some sheet and a target that works. */
export function keptSlicers(workbook: Workbook): KeptSlicers {
	const book = workbook.slicers;
	const slicers = new Set<string>();
	const timelines = new Set<string>();
	if (!book) return { slicers, timelines };
	const framed = { slicer: new Set<string>(), timeline: new Set<string>() };
	for (const sheet of workbook.sheets)
		for (const drawing of sheet.drawings)
			if (drawing.kind === 'slicer' || drawing.kind === 'timeline')
				framed[drawing.kind].add(drawing.name);
	for (const slicer of book.slicers) {
		const cache = book.caches.find((entry) => entry.name === slicer.cache);
		if (cache && framed.slicer.has(slicer.name) && slicerCacheKept(workbook, cache))
			slicers.add(slicer.name);
	}
	for (const timeline of book.timelines) {
		const cache = book.timelineCaches.find((entry) => entry.name === timeline.cache);
		if (cache && framed.timeline.has(timeline.name) && timelineCacheKept(workbook, cache))
			timelines.add(timeline.name);
	}
	return { slicers, timelines };
}

/**
 * Runs an edit that can remove a table, a table column or a sheet, then removes (with their
 * caches, frames and cache names) the slicers and timelines the edit left without a target or a
 * frame. Only ones kept before the edit are removed; the placeholders a file brings are drawings
 * outside the slicer book and stay.
 * The slicer book is replaced, never mutated, so the `meta` and `workbook` undo scopes restore it.
 */
export function sweepingSlicers<T>(workbook: Workbook, edit: () => T): T {
	const before = workbook.slicers ? keptSlicers(workbook) : undefined;
	const result = edit();
	if (before) {
		const now = keptSlicers(workbook);
		removeSlicers(
			workbook,
			(slicer) => before.slicers.has(slicer.name) && !now.slicers.has(slicer.name),
		);
		removeTimelines(
			workbook,
			(timeline) => before.timelines.has(timeline.name) && !now.timelines.has(timeline.name),
		);
	}
	return result;
}
