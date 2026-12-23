// Reports that cannot be saved. Every edit here lays a report out before it accepts it, but a co-author
// can send any definition, and one bad report must not keep everybody from saving the workbook.
import type { PivotTable, Workbook } from '../model';
import { detachSlicerPivot, removeSlicers, removeTimelines } from '../slicer/book';
import { slicerPivotTargets } from '../slicer/targets';

export class UnwritablePivots extends Error {
	constructor(readonly pivots: ReadonlySet<PivotTable>) {
		super('A PivotTable cannot be laid out.');
	}
}

/** What to tell someone whose save left a report out. */
export const PIVOT_LEFT_OUT_MESSAGE =
	'A PivotTable could not be saved because its definition is not valid. Its cells were saved.';

/** A copy to save without `gone` and the slicers that filter only them. The cells stay. */
export function withoutPivots(workbook: Workbook, gone: ReadonlySet<PivotTable>): Workbook {
	const copy: Workbook = {
		...workbook,
		sheets: workbook.sheets.map((sheet) => {
			const { pivotTables, drawings } = sheet;
			if (!pivotTables && !drawings.some(({ kind }) => kind === 'slicer' || kind === 'timeline'))
				return sheet;
			return {
				...sheet,
				...(pivotTables && { pivotTables: pivotTables.filter((pivot) => !gone.has(pivot)) }),
			};
		}),
	};
	for (const { sheetId, pivotTables } of workbook.sheets)
		for (const pivot of pivotTables ?? [])
			if (gone.has(pivot)) detachSlicerPivot(copy, sheetId, pivot.name);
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
