// SUBTOTAL skips the rows a table filter or a table slicer hides, live and after save and load.
// A table filters through its own auto-filter, so a sheet whose only filters are table filters
// has no `sheet.autoFilter`; the rows it hides are known only by their `filteredOut` label.
import { describe, expect, it } from 'vitest';
import { parseRange } from './address';
import { getCell } from './cells';
import { createEditSession } from './edit/session';
import { isFilteredRow } from './filter-rows';
import type { Workbook } from './model';
import { loadXlsx } from './read';
import { applyTableFilter } from './slicer/table-filter';
import { createWorkbook } from './workbook';
import { saveXlsx } from './write';

const range = (ref: string) => {
	const result = parseRange(ref);
	if (!result) throw new Error(ref);
	return result;
};

const ROWS = [
	['k', 'v'],
	['keep', 10],
	['drop', 20],
	['keep', 30],
	['drop', 40],
	['keep', 50],
];

/** Table1 over A1:B6 with no sheet auto-filter; E1 sums the table's value column. */
function tableBook() {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { autoRowHeight: false });
	session.setRangeValues(0, { row: 0, col: 0 }, ROWS);
	session.createTable(0, range('A1:B6'), true);
	session.setCellInput(0, 0, 4, '=SUBTOTAL(9,B2:B6)');
	session.setCellInput(0, 1, 4, '=SUBTOTAL(109,B2:B6)');
	session.setCellInput(0, 2, 4, '=AGGREGATE(9,5,B2:B6)');
	return { workbook, session, sheet: workbook.sheets[0]! };
}

type Sheet = Workbook['sheets'][number];
const subtotal = (sheet: Sheet) => getCell(sheet, 0, 4)?.value;
const subtotal109 = (sheet: Sheet) => getCell(sheet, 1, 4)?.value;
const aggregate = (sheet: Sheet) => getCell(sheet, 2, 4)?.value;
const filteredRows = (sheet: Sheet) =>
	[...sheet.rowInfo].filter(([, info]) => info.filteredOut).map(([row]) => row);
const reopen = async (workbook: Workbook) => (await loadXlsx(await saveXlsx(workbook))).sheets[0]!;

describe('SUBTOTAL skips rows a table filter hides', () => {
	it('has no sheet auto-filter, so only the row label can say a row is filtered out', () => {
		const { sheet } = tableBook();
		expect(sheet.autoFilter).toBeUndefined();
		expect(subtotal(sheet)).toBe(150);
	});

	it('skips the rows a table slicer hides, live and after save and load', async () => {
		const { session, sheet, workbook } = tableBook();
		session.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'k' });
		session.setSlicerSelection('Slicer_k', ['keep']);
		expect(sheet.autoFilter).toBeUndefined();
		expect(filteredRows(sheet)).toEqual([2, 4]);
		expect(subtotal(sheet)).toBe(90);
		expect(subtotal109(sheet)).toBe(90);
		expect(aggregate(sheet)).toBe(90);

		const reopened = await reopen(workbook);
		expect(reopened.autoFilter).toBeUndefined();
		expect(filteredRows(reopened)).toEqual([2, 4]);
		expect(subtotal(reopened)).toBe(90);
	});

	it('skips the rows a table column filter hides, live and after save and load', async () => {
		const { session, sheet, workbook } = tableBook();
		sheet.tables[0]!.columns[0]!.filter = { values: ['keep'] };
		applyTableFilter(workbook, sheet, sheet.tables[0]!);
		session.setCellInput(0, 0, 4, '=SUBTOTAL(9,B2:B6)'); // recalculate against the new filter state
		expect(sheet.autoFilter).toBeUndefined();
		expect(subtotal(sheet)).toBe(90);

		const reopened = await reopen(workbook);
		expect(reopened.tables[0]!.columns[0]!.filter).toEqual({ values: ['keep'] });
		expect(subtotal(reopened)).toBe(90);
	});

	it('keeps a row filtered out when its key is edited to match (an edit does not re-apply the table filter)', async () => {
		const { session, sheet, workbook } = tableBook();
		session.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'k' });
		session.setSlicerSelection('Slicer_k', ['keep']);
		session.setCellInput(0, 2, 0, 'keep');
		expect(filteredRows(sheet)).toEqual([2, 4]);
		expect(subtotal(sheet)).toBe(90);

		const reopened = await reopen(workbook);
		expect(subtotal(reopened)).toBe(90);
	});

	it('does not count a row hidden by hand in a sheet with a table as filtered out', () => {
		const { session, sheet, workbook } = tableBook();
		session.setHidden(0, 'row', [2], true);
		expect(isFilteredRow(workbook, sheet, 2)).toBe(false);
		// SUBTOTAL(9) counts a hand-hidden row (only 109 skips it).
		expect(subtotal(sheet)).toBe(150);
		expect(subtotal109(sheet)).toBe(130);
	});

	it('a workbook loaded from the saved bytes gives the same SUBTOTAL', async () => {
		const { session, workbook } = tableBook();
		session.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'k' });
		session.setSlicerSelection('Slicer_k', ['keep']);
		const loaded = await loadXlsx(await saveXlsx(workbook));
		expect(subtotal(loaded.sheets[0]!)).toBe(90);
	});

	it('still skips the rows of a sheet auto-filter (unchanged)', () => {
		const workbook = createWorkbook();
		const session = createEditSession(workbook, { autoRowHeight: false });
		session.setRangeValues(0, { row: 0, col: 0 }, ROWS);
		session.setCellInput(0, 0, 4, '=SUBTOTAL(9,B2:B6)');
		session.setAutoFilter(0, range('A1:B6'));
		session.filterColumn(0, 0, ['keep']);
		expect(subtotal(workbook.sheets[0]!)).toBe(90);
	});
});
