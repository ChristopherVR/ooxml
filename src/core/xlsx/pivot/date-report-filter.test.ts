import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { pivotShareable, pivotUnsharedReason } from './share-limit';

const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));

describe('a date field as the report filter', () => {
	it.each([undefined, 45_245])('shows, saves and reads back item %s', async (item) => {
		// Excel's own cache for a date field; only the placement of the field changes.
		const wb = await loadXlsx(fixture('date-values'));
		const sheet = wb.sheets.findIndex((ws) => ws.pivotTables?.length);
		const edit = createEditSession(wb);
		edit.updatePivotTable(sheet, 'DateFilterPivot', {
			valueField: 'Amount',
			additionalValues: [],
			pageFilter: { field: 'Date', ...(item === undefined ? {} : { item }) },
		});
		const pivot = wb.sheets[sheet]!.pivotTables![0]!;
		const total = pivot.records
			.filter((record) => item === undefined || record[0] === item)
			.reduce((sum, record) => sum + (record[3] as number), 0);
		expect(pivotGrid(pivot).values.at(-1)).toEqual(['Grand Total', total]);

		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		const read = again.sheets[sheet]!.pivotTables![0]!;
		expect(read.pageFilter).toEqual(pivot.pageFilter);
		expect(pivotGrid(read).values).toEqual(pivotGrid(pivot).values);
		// Still editable: another date can be chosen.
		createEditSession(again).updatePivotTable(sheet, read.name, {
			pageFilter: { field: 'Date', item: 45_280 },
		});
		expect(pivotGrid(again.sheets[sheet]!.pivotTables![0]!).values.at(-1)).toEqual([
			'Grand Total',
			20,
		]);
	});
});

/** Two date fields: `Sold` on the rows, `Paid` for a timeline. */
function twoDates() {
	const wb = createWorkbook({ sheets: ['Data', 'Report'] });
	const edit = createEditSession(wb, { autoRowHeight: false });
	const rows = [
		['Sold', 'Paid', 'Amount'],
		['2025-01-10', '2025-02-01', '1'],
		['2025-01-20', '2025-03-01', '2'],
		['2025-02-10', '2025-03-05', '4'],
		['2025-03-10', '2025-03-20', '8'],
	];
	rows.forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	const make = (row: number) =>
		edit.createPivotTable(
			1,
			{ row, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Sold', valueField: 'Amount' },
		);
	return { wb, edit, make };
}
const range = { start: '2025-03-01T00:00:00', end: '2025-03-31T00:00:00' };

describe('timelines beside other filters and on several reports', () => {
	it('combines a timeline with a Date Filter on another field', async () => {
		const { wb, edit, make } = twoDates();
		const name = make(0);
		const sold = wb.sheets[0]!.rows.get(3)!.get(0)!.value as number;
		edit.updatePivotTable(1, name, { condition: { kind: 'dateOlderThan', value: sold + 1 } });
		const timeline = edit.insertTimeline(1, { pivot: name, field: 'Paid' });
		edit.setTimelineSelection(`NativeTimeline_${timeline}`, range);
		const total = (book: typeof wb) =>
			pivotGrid(book.sheets[1]!.pivotTables![0]!).values.at(-1)?.[1];
		expect(total(wb)).toBe(6);
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		expect(total(again)).toBe(6);
		expect(() => edit.insertTimeline(1, { pivot: name, field: 'Sold' })).toThrow(/Clear/);
	});

	it('keeps a timeline and a Date Filter that a file has on the same field', async () => {
		const { wb, edit, make } = twoDates();
		const name = make(0);
		const timeline = edit.insertTimeline(1, { pivot: name, field: 'Sold' });
		const cache = `NativeTimeline_${timeline}`;
		edit.setTimelineSelection(cache, { start: '2025-01-15T00:00:00', end: '2025-03-31T00:00:00' });
		const sold = wb.sheets[0]!.rows.get(3)!.get(0)!.value as number;
		const older = { kind: 'dateOlderThan' as const, value: sold + 1 };
		expect(() => edit.updatePivotTable(1, name, { condition: older })).toThrow(/timeline/);

		// A file that holds both: the saved cells below are what both leave.
		wb.sheets[1]!.pivotTables![0]!.condition = older;
		const report = wb.sheets[1]!.pivotTables![0]!;
		edit.updatePivotTable(1, name, { valueNumberFormat: '0.0' });
		expect(pivotGrid(wb.sheets[1]!.pivotTables![0]!).values.at(-1)?.[1]).toBe(6);
		expect(report.dateFilter?.field).toBe('Sold');
		// Refresh All takes such a report too; a room does not, as older releases cannot save it.
		edit.setCellInput(0, 3, 2, '5');
		expect(edit.refreshAllPivotTables()).toEqual([]);
		expect(pivotGrid(wb.sheets[1]!.pivotTables![0]!).values.at(-1)?.[1]).toBe(7);
		edit.undo();
		edit.undo();
		expect(pivotUnsharedReason(wb.sheets[1]!.pivotTables![0]!)).toBe('dateFilters');
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		const read = again.sheets[1]!.pivotTables![0]!;
		expect([read.condition?.kind, read.dateFilter?.field]).toEqual(['dateOlderThan', 'Sold']);
		// Either of the two can still change or go.
		const next = createEditSession(again);
		next.setTimelineSelection(cache, null);
		expect(pivotGrid(again.sheets[1]!.pivotTables![0]!).values.at(-1)?.[1]).toBe(7);
		expect(pivotShareable(again.sheets[1]!.pivotTables![0]!)).toBe(true);
		expect(next.refreshAllPivotTables()).toEqual([]);
		expect(() =>
			next.setTimelineSelection(cache, {
				start: '2025-02-01T00:00:00',
				end: '2025-02-28T00:00:00',
			}),
		).toThrow(/Clear/);
	});

	it('refuses a new Date Filter on the field of a timeline without a selection', () => {
		const { edit, make } = twoDates();
		const name = make(0);
		edit.insertTimeline(1, { pivot: name, field: 'Sold' });
		expect(() =>
			edit.updatePivotTable(1, name, { condition: { kind: 'dateOlderThan', value: 45_700 } }),
		).toThrow(/timeline/);
	});

	it('connects one timeline to two reports', async () => {
		const { wb, edit, make } = twoDates();
		const names = [make(0), make(20)];
		// One cache, as a workbook has it whose second report was made from the first.
		for (const pivot of wb.sheets[1]!.pivotTables!) pivot.cacheId = 1;
		const cache = `NativeTimeline_${edit.insertTimeline(1, { pivot: names[0]!, field: 'Paid' })}`;
		edit.setTimelineSelection(cache, range);
		edit.setSlicerConnections(
			cache,
			names.map((name) => ({ sheet: 1, name })),
		);
		const totals = (book: typeof wb) =>
			book.sheets[1]!.pivotTables!.map((pivot) => pivotGrid(pivot).values.at(-1)?.[1]);
		expect(totals(wb)).toEqual([14, 14]);
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		expect(again.slicers?.timelineCaches[0]?.pivots).toHaveLength(2);
		expect(totals(again)).toEqual([14, 14]);
	});
});
