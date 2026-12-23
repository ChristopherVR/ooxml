// Reports that cannot be saved. Every edit here lays a report out before it accepts it, but a co-author
// can send any definition, and one bad report must not keep everybody from saving the workbook.
import { chartKitFor } from '../chart-engine';
import type { ChartObject, PivotTable, Workbook } from '../model';
import { detachSlicerPivot, removeSlicers, removeTimelines } from '../slicer/book';
import { slicerPivotTargets } from '../slicer/targets';

/**
 * A copy to save without `gone` and the slicers that filter only them. The cells stay, and so do the
 * charts, with the data they show.
 */
export function withoutPivots(workbook: Workbook, gone: ReadonlySet<PivotTable>): Workbook {
	const copy: Workbook = {
		...workbook,
		sheets: workbook.sheets.map((sheet) => {
			const { pivotTables, drawings } = sheet;
			if (!pivotTables && !drawings.length) return sheet;
			return {
				...sheet,
				...(pivotTables && { pivotTables: pivotTables.filter((pivot) => !gone.has(pivot)) }),
			};
		}),
	};
	// A chart that cannot be edited stays as the file has it.
	const charts = {
		...workbook,
		sheets: workbook.sheets.map((sheet) => ({
			...sheet,
			drawings: sheet.drawings.filter((item) => item.kind === 'chart' && !item.editBlocked),
		})),
	};
	const kit = chartKitFor(charts);
	for (const { name, sheetId, pivotTables } of workbook.sheets)
		for (const pivot of pivotTables ?? []) {
			if (!gone.has(pivot)) continue;
			detachSlicerPivot(copy, sheetId, pivot.name);
			for (const [index, next] of kit?.detachPivotCharts(charts, name, pivot.name) ?? []) {
				const sheet = copy.sheets[index]!;
				sheet.drawings = sheet.drawings.map((item) => next.get(item as ChartObject) ?? item);
			}
		}
	const { caches = [], timelineCaches = [] } = copy.slicers ?? {};
	const dead = new Set(
		[...caches, ...timelineCaches]
			.filter(
				(cache) =>
					slicerPivotTargets(workbook, cache).length > 0 && !slicerPivotTargets(copy, cache).length,
			)
			.map(({ name }) => name),
	);
	removeSlicers(copy, ({ cache }) => dead.has(cache));
	removeTimelines(copy, ({ cache }) => dead.has(cache));
	return copy;
}
