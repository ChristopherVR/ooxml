// A table slicer follows its table. Every edit that removes a table or the
// slicer's column also removes the slicer, its cache and its frame, so the live model equals what
// a save and reload gives (the reader keeps a slicer only when `settleSlicers` accepts it), and
// undo and redo bring the table and the slicer back together.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { slicerTarget } from './items';
import { keptSlicers } from './kept';

const R = (ref: string) => {
	const range = parseRange(ref);
	if (!range) throw new Error(ref);
	return range;
};

/** What a user can see of the slicers: names, what each filters, frames and cache names. */
function shape(wb: Workbook) {
	const book = wb.slicers;
	return {
		slicers: (book?.slicers ?? []).map((s) => s.name).sort(),
		timelines: (book?.timelines ?? []).map((t) => t.name).sort(),
		targets: (book?.caches ?? [])
			.map((cache) => {
				const target = slicerTarget(wb, cache);
				return target?.kind === 'table'
					? `${cache.name} -> ${target.table.name}[${target.table.columns[target.offset]!.name}]`
					: `${cache.name} -> ${target?.kind ?? 'nothing'}`;
			})
			.sort(),
		frames: wb.sheets.map((sheet) =>
			sheet.drawings
				.filter((d) => d.kind === 'slicer' || d.kind === 'timeline')
				.map((d) => d.name)
				.sort(),
		),
		names: wb.definedNames
			.map((n) => n.name)
			.filter((n) => n.startsWith('Slicer_') || n.startsWith('NativeTimeline_'))
			.sort(),
	};
}

const reloaded = async (wb: Workbook) => loadXlsx(await saveXlsx(wb));

function setup(extraSheets: string[] = ['Report']) {
	const wb = createWorkbook({ sheets: ['Data', ...extraSheets] });
	const s = createEditSession(wb);
	s.setRangeValues(0, { row: 0, col: 0 }, [
		['Name', 'Qty', 'Price'],
		['a', 1, 10],
		['b', 2, 20],
		['c', 1, 30],
	]);
	s.createTable(0, R('A1:C4'), true);
	return { wb, s };
}

/** Live == reload now, and again after undo and after redo. */
async function checkEdit(wb: Workbook, s: EditSession, edit: () => void) {
	const before = shape(wb);
	expect(shape(await reloaded(wb))).toEqual(before);
	edit();
	const after = shape(wb);
	expect(shape(await reloaded(wb))).toEqual(after);
	s.undo();
	expect(shape(wb)).toEqual(before);
	expect(shape(await reloaded(wb))).toEqual(before);
	s.redo();
	expect(shape(wb)).toEqual(after);
	expect(shape(await reloaded(wb))).toEqual(after);
	return { before, after };
}

describe('a table slicer follows its table', () => {
	it('convert to range removes the slicer, its cache and its frame; undo restores them', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { before, after } = await checkEdit(wb, s, () => s.convertTableToRange(0, 0));
		expect(before.slicers).toEqual(['Qty']);
		expect(after.slicers).toEqual([]);
		expect(after.names).toEqual([]);
		expect(wb.slicers?.caches ?? []).toEqual([]);
		expect(wb.slicers?.removedParts ?? []).toEqual([]);
	});

	it('deleting the slicer column removes that slicer; undo restores the column and the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.deleteColumns(0, 1, 1));
		expect(after.slicers).toEqual([]);
		expect(after.frames).toEqual([[], []]);
	});

	it('deleting another column keeps the slicer on the same column, saved and reloaded', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Price' });
		const { after } = await checkEdit(wb, s, () => s.deleteColumns(0, 0, 1));
		expect(after.targets).toEqual(['Slicer_Price -> Table1[Price]']);
	});

	it('deleting every row of the table removes the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.deleteRows(0, 0, 4));
		expect(after.slicers).toEqual([]);
	});

	it('deleting the table cells with a shift removes the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.deleteCellsShift(0, R('A1:C4'), 'up'));
		expect(after.slicers).toEqual([]);
	});

	it('deleting a column from a banded delete removes only the slicer of that column', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Price' });
		const { after } = await checkEdit(wb, s, () => s.deleteCellsShift(0, R('B1:B4'), 'left'));
		expect(after.targets).toEqual(['Slicer_Price -> Table1[Price]']);
	});

	it('deleting the sheet that holds the table removes the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.deleteSheet(0));
		expect(after.slicers).toEqual([]);
	});

	it('deleting the sheet that holds only the slicer frame removes the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		// A file can draw a slicer on another sheet than its table.
		wb.sheets[1]!.drawings.push(...wb.sheets[0]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () => s.deleteSheet(1));
		expect(before.frames).toEqual([[], ['Qty']]);
		expect(after.slicers).toEqual([]);
	});

	it('resizing the table past the slicer column removes the slicer and undo restores a frame on another sheet', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		wb.sheets[1]!.drawings.push(...wb.sheets[0]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () => s.resizeTable(0, 0, R('A1:A4')));
		expect(before.frames).toEqual([[], ['Qty']]);
		expect(after.slicers).toEqual([]);
	});

	it('resizing the table within the slicer column keeps the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.resizeTable(0, 0, R('A1:C3')));
		expect(after.slicers).toEqual(['Qty']);
	});

	it('turning the header row off removes the slicer, as the reader would', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.updateTable(0, 0, { headerRow: false }));
		expect(after.slicers).toEqual([]);
	});

	it('leaves the slicers of another table alone', async () => {
		const { wb, s } = setup();
		s.setRangeValues(0, { row: 0, col: 6 }, [
			['Item', 'Cost'],
			['x', 1],
			['y', 2],
		]);
		s.createTable(0, R('G1:H3'), true);
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		s.insertSlicer(0, { kind: 'table', table: 'Table2', column: 'Cost' });
		const { after } = await checkEdit(wb, s, () => s.convertTableToRange(0, 'Table1'));
		expect(after.targets).toEqual(['Slicer_Cost -> Table2[Cost]']);
	});

	it('deleting the sheet that holds a PivotTable removes its slicer', async () => {
		const { wb, s } = setup(['Summary']);
		s.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C4', rowField: 'Name', valueField: 'Price' },
		);
		s.insertSlicer(1, { kind: 'pivot', pivot: 'PivotTable1', field: 'Name' });
		wb.sheets[0]!.drawings.push(...wb.sheets[1]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () => s.deleteSheet(1));
		expect(before.slicers).toEqual(['Name']);
		expect(after.slicers).toEqual([]);
	});

	it('deleting the sheet that holds a PivotTable removes its timeline', async () => {
		const { wb, s } = setup(['Summary']);
		['Day', '2025-01-15', '2025-02-15', '2025-03-15'].forEach((value, row) =>
			s.setCellInput(0, row, 3, value),
		);
		s.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:D4', rowField: 'Name', valueField: 'Price' },
		);
		s.insertTimeline(1, { pivot: 'PivotTable1', field: 'Day' });
		wb.sheets[0]!.drawings.push(...wb.sheets[1]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () => s.deleteSheet(1));
		expect(before.timelines).toEqual(['Day']);
		expect(after.timelines).toEqual([]);
	});

	it('updateTable with a new range on a table that has a slicer undoes a frame on another sheet', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		wb.sheets[1]!.drawings.push(...wb.sheets[0]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () =>
			s.updateTable(0, 0, { range: R('A1:A4') }),
		);
		expect(before.frames).toEqual([[], ['Qty']]);
		expect(after.slicers).toEqual([]);
	});

	it('a style-only table option keeps the slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		const { after } = await checkEdit(wb, s, () => s.updateTable(0, 0, { showRowStripes: false }));
		expect(after.slicers).toEqual(['Qty']);
	});

	it('deleting the sheet that holds only a frame removes a PivotTable slicer and a timeline', async () => {
		const { wb, s } = setup(['Summary', 'Extra']);
		['Day', '2025-01-15', '2025-02-15', '2025-03-15'].forEach((value, row) =>
			s.setCellInput(0, row, 3, value),
		);
		s.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:D4', rowField: 'Name', valueField: 'Price' },
		);
		s.insertSlicer(1, { kind: 'pivot', pivot: 'PivotTable1', field: 'Name' });
		s.insertTimeline(1, { pivot: 'PivotTable1', field: 'Day' });
		wb.sheets[2]!.drawings.push(...wb.sheets[1]!.drawings.splice(0));
		const { before, after } = await checkEdit(wb, s, () => s.deleteSheet(2));
		expect([before.slicers, before.timelines]).toEqual([['Name'], ['Day']]);
		expect([after.slicers, after.timelines]).toEqual([[], []]);
	});

	it('leaves a slicer the reader would not have kept before the edit alone', async () => {
		const { wb, s } = setup();
		s.setRangeValues(0, { row: 0, col: 6 }, [['Item'], ['x']]);
		s.createTable(0, R('G1:G2'), true);
		s.insertSlicer(0, { kind: 'table', table: 'Table2', column: 'Item' });
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		// A model edited by hand: the slicer's table is gone but its frame is drawn.
		wb.sheets[0]!.tables = wb.sheets[0]!.tables.filter((t) => t.name !== 'Table2');
		s.convertTableToRange(0, 'Table1');
		expect(wb.slicers!.slicers.map((slicer) => slicer.name)).toEqual(['Item']);
	});
});

describe('table column ids written for a table', () => {
	const ids = async (wb: Workbook) => {
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const xml = await zip.file('xl/tables/table1.xml')!.async('string');
		return [...xml.matchAll(/<tableColumn id="(\d+)"/g)].map((m) => Number(m[1]));
	};

	it('writes 1, 2, 3 for a table whose columns have no ids', async () => {
		const { wb } = setup();
		expect(await ids(wb)).toEqual([1, 2, 3]);
	});

	it('keeps each column its own id after a column before it is deleted', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Price' });
		s.deleteColumns(0, 0, 1);
		expect(await ids(wb)).toEqual([2, 3]);
	});

	it('gives a column with a repeated id, or none, the lowest free id', async () => {
		const { wb } = setup();
		const columns = wb.sheets[0]!.tables[0]!.columns;
		columns[1]!.sourceId = 2;
		columns[2]!.sourceId = 2;
		expect(await ids(wb)).toEqual([1, 2, 3]);
	});

	it('keeps a sliced new column in imported table XML after an earlier new column is deleted', async () => {
		const wb = await reloaded(setup().wb);
		const table = wb.sheets[0]!.tables[0]!;
		expect(table.partName).toBe('xl/tables/table1.xml');
		expect(table.columns.map((column) => column.sourceId)).toEqual([1, 2, 3]);

		const s = createEditSession(wb);
		s.insertColumns(0, 1, 2);
		const inserted = wb.sheets[0]!.tables[0]!.columns[2]!;
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: inserted.name });
		expect(wb.sheets[0]!.tables[0]!.columns[2]!.sourceId).toBe(5);
		s.deleteColumns(0, 1, 1);
		const beforeSave = shape(wb);
		expect(beforeSave.targets).toHaveLength(1);
		expect(await ids(wb)).toEqual([1, 5, 2, 3]);
		expect(shape(await reloaded(wb))).toEqual(beforeSave);
	});

	it('does not hand the same free id to two columns without one', async () => {
		const { wb } = setup();
		const columns = wb.sheets[0]!.tables[0]!.columns;
		columns[1]!.sourceId = 2;
		expect(await ids(wb)).toEqual([1, 2, 3]);
	});
});

describe('a slicer keeps its column after a column is inserted into the table', () => {
	it('a second slicer does not take the id of the inserted column', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		s.insertColumns(0, 1, 1);
		const { after } = await checkEdit(wb, s, () =>
			s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Price' }),
		);
		expect(after.targets).toEqual(['Slicer_Price -> Table1[Price]', 'Slicer_Qty -> Table1[Qty]']);
		const ids = wb.sheets[0]!.tables[0]!.columns.map((column) => column.sourceId);
		expect(new Set(ids).size).toBe(ids.length);
	});
});

describe('the keep rule the reader and the edits share', () => {
	it('a table with unmodelled filters does not keep its slicer', async () => {
		const { wb, s } = setup();
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		expect([...keptSlicers(wb).slicers]).toEqual(['Qty']);
		wb.sheets[0]!.tables[0]!.filterNotModeled = true;
		expect([...keptSlicers(wb).slicers]).toEqual([]);
	});

	it('a PivotTable slicer on a field that is the report filter is not kept, and a reload drops it', async () => {
		const { wb, s } = setup(['Summary']);
		s.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C4', rowField: 'Name', valueField: 'Price' },
		);
		s.insertSlicer(1, { kind: 'pivot', pivot: 'PivotTable1', field: 'Qty' });
		expect([...keptSlicers(wb).slicers]).toEqual(['Qty']);
		expect((await reloaded(wb)).slicers?.slicers.map((slicer) => slicer.name)).toEqual(['Qty']);
		wb.sheets[1]!.pivotTables![0]!.pageFilter = { field: 'Qty' };
		expect([...keptSlicers(wb).slicers]).toEqual([]);
		expect((await reloaded(wb)).slicers?.slicers ?? []).toEqual([]);
	});
});
