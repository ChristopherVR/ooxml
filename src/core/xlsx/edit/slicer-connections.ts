import type { PivotTable, Workbook } from '../model';
import { cloneBook } from '../slicer/book';
import { connectablePivots, slicerPivotTargets } from '../slicer/connections';
import { hiddenItemKeys } from '../pivot/item-filters';
import type { EditContext } from './context';
import { filterSlicerPivot } from './slicers';

/** A PivotTable by sheet index and name. */
export interface SlicerConnectionRef {
	sheet: number;
	name: string;
}

/** One line of the Report Connections dialog. */
export interface SlicerConnection extends SlicerConnectionRef {
	/** The sheet's name, which the dialog shows beside the PivotTable's. */
	sheetName: string;
	connected: boolean;
}

function pivotCacheOf(workbook: Workbook, cacheName: string) {
	const cache = workbook.slicers?.caches.find((entry) => entry.name === cacheName);
	if (!cache) throw new Error('The slicer is not available.');
	if (cache.source.kind !== 'pivot')
		throw new Error('Report Connections are available for PivotTable slicers.');
	return cache;
}

/**
 * Report Connections: the PivotTables built on the slicer's pivot cache and whether the slicer
 * filters each, in sheet order.
 */
export function slicerConnections(workbook: Workbook, cacheName: string): SlicerConnection[] {
	const cache = pivotCacheOf(workbook, cacheName);
	const connected = new Set(slicerPivotTargets(workbook, cache).map(({ pivot }) => pivot));
	return connectablePivots(workbook, cache).map(({ sheet, sheetIndex, pivot }) => ({
		sheet: sheetIndex,
		name: pivot.name,
		sheetName: sheet.name,
		connected: connected.has(pivot),
	}));
}

/**
 * Connects the slicer to exactly the given PivotTables (Report Connections). Excel 16 applies
 * the slicer's selection to a newly connected report and clears it from a disconnected one; both
 * are refreshed. The session makes the change one undoable step.
 */
export function setSlicerConnections(
	ctx: EditContext,
	cacheName: string,
	pivots: readonly SlicerConnectionRef[],
): void {
	const { workbook } = ctx;
	const cache = pivotCacheOf(workbook, cacheName);
	const allowed = connectablePivots(workbook, cache);
	const chosen = pivots.map((ref) => {
		const found = allowed.find(
			({ sheetIndex, pivot }) => sheetIndex === ref.sheet && pivot.name === ref.name,
		);
		if (!found) throw new Error('Choose PivotTables built on the data of the slicer.');
		return found;
	});
	if (!chosen.length) throw new Error('Connect the slicer to at least one PivotTable.');
	if (new Set(chosen.map(({ pivot }) => pivot)).size !== chosen.length)
		throw new Error('Choose PivotTables built on the data of the slicer.');
	const current = slicerPivotTargets(workbook, cache);
	const field = cache.sourceName;
	const hidden = current[0] ? hiddenItemKeys(current[0].pivot, field) : new Set<string>();
	const isCurrent = (pivot: PivotTable) => current.some((entry) => entry.pivot === pivot);
	const added = chosen.filter(({ pivot }) => !isCurrent(pivot));
	if (added.some(({ pivot }) => pivot.condition || pivot.moreConditions?.length))
		throw new Error('Clear the PivotTable condition before connecting a slicer.');
	const removed = current.filter(({ pivot }) => !chosen.some((entry) => entry.pivot === pivot));
	const refs = chosen.map(({ sheet, pivot }) => ({ tabId: sheet.sheetId, name: pivot.name }));
	ctx.run(
		'Report Connections',
		'view',
		[{ kind: 'meta' }],
		() => {
			const book = cloneBook(workbook);
			const entry = book.caches.find((item) => item.name === cacheName)!;
			if (entry.source.kind === 'pivot') entry.source.pivots = refs;
			book.dirty = true;
			workbook.slicers = book;
		},
		{ structural: false },
	);
	for (const { sheetIndex, pivot } of added)
		if (hidden.size || hiddenItemKeys(pivot, field).size)
			filterSlicerPivot(
				ctx,
				sheetIndex,
				livePivot(workbook, sheetIndex, pivot),
				field,
				hidden,
				false,
			);
	for (const { sheetIndex, pivot } of removed)
		if (hiddenItemKeys(pivot, field).size)
			filterSlicerPivot(
				ctx,
				sheetIndex,
				livePivot(workbook, sheetIndex, pivot),
				field,
				new Set(),
				true,
			);
}

/** The PivotTable object the sheet holds now (refreshing a sibling may have replaced it). */
function livePivot(workbook: Workbook, sheet: number, pivot: PivotTable): PivotTable {
	return workbook.sheets[sheet]?.pivotTables?.find((entry) => entry.name === pivot.name) ?? pivot;
}
