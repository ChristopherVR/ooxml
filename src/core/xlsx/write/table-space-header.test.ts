// Excel keeps a table column whose header cell is a single space, and names the column " " in the
// table part. The writer treated a header of only spaces as blank, so a save named the column
// `Column1` and wrote `Column1` into the header cell: a workbook with such a header came back from a
// save with a changed cell.
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

/** A workbook with a 3-column table whose first header cell is `header`. */
function book(header: string) {
	const wb = createWorkbook({ sheets: ['S'] });
	const sh = wb.sheets[0]!;
	putCell(sh, 0, 0, { value: header });
	putCell(sh, 0, 1, { value: 'Plan' });
	putCell(sh, 0, 2, { value: 'Actual' });
	putCell(sh, 1, 0, { value: 'North' });
	putCell(sh, 1, 1, { value: 1.5 });
	putCell(sh, 1, 2, { value: 2.5 });
	sh.tables.push({
		id: 1,
		name: 'Table1',
		displayName: 'Table1',
		range: { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
		headerRow: true,
		totalsRow: false,
		columns: [{ name: header }, { name: 'Plan' }, { name: 'Actual' }],
	});
	return wb;
}

function tablePart(bytes: Uint8Array): string {
	const parts = unzipSync(bytes);
	return strFromU8(parts[Object.keys(parts).find((n) => n.startsWith('xl/tables/'))!]!);
}

describe('a table header cell that is only spaces', () => {
	it('keeps the header cell and the column name through a save and a reload', async () => {
		const bytes = await saveXlsx(book(' '));
		expect(tablePart(bytes)).toContain('name=" "');
		const again = await loadXlsx(bytes);
		expect(getCell(again.sheets[0]!, 0, 0)?.value).toBe(' ');
		expect(again.sheets[0]!.tables[0]!.columns.map((c) => c.name)).toEqual([' ', 'Plan', 'Actual']);
	});

	it('keeps two spaces apart from one', async () => {
		const wb = book(' ');
		putCell(wb.sheets[0]!, 0, 1, { value: '  ' });
		wb.sheets[0]!.tables[0]!.columns[1] = { name: '  ' };
		const again = await loadXlsx(await saveXlsx(wb));
		expect(getCell(again.sheets[0]!, 0, 0)?.value).toBe(' ');
		expect(getCell(again.sheets[0]!, 0, 1)?.value).toBe('  ');
	});

	it('still names an empty header cell ColumnN, as Excel does', async () => {
		const again = await loadXlsx(await saveXlsx(book('')));
		expect(getCell(again.sheets[0]!, 0, 0)?.value).toBe('Column1');
		expect(again.sheets[0]!.tables[0]!.columns[0]!.name).toBe('Column1');
	});
});
