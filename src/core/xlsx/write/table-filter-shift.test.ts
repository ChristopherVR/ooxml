import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { parseRange } from '../address';
import { getCell } from '../cells';
import { loadXlsx } from '../read/load';
import { saveXlsx } from './save';
import { HEAD, R, X, miniPackage, ws } from './mini-package-fixtures';
import { bandShiftAllowed } from '../edit/cell-shift';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';

/** Loads a complete table package with a criterion on one original column. */
async function filteredTable(
	filterCol = 2,
	filterBody = '<filters><filter val="20"/></filters>',
	hideButton = false,
) {
	const headers = ['Item', 'Qty', 'Amt'];
	const rows =
		'<row r="1">' +
		headers
			.map(
				(text, c) =>
					`<c r="${String.fromCharCode(65 + c)}1" t="inlineStr"><is><t>${text}</t></is></c>`,
			)
			.join('') +
		'</row>' +
		'<row r="2"><c r="A2" t="inlineStr"><is><t>a</t></is></c><c r="B2"><v>2</v></c><c r="C2"><v>20</v></c></row>' +
		'<row r="3"><c r="A3" t="inlineStr"><is><t>b</t></is></c><c r="B3"><v>3</v></c><c r="C3"><v>30</v></c></row>';
	const table = `${HEAD}<table xmlns="${X}" id="1" name="Sales" displayName="Sales" ref="A1:C3"><autoFilter ref="A1:C3"><filterColumn colId="${filterCol}"${hideButton ? ' hiddenButton="1"' : ''}>${filterBody}</filterColumn></autoFilter><tableColumns count="3">${headers.map((name, i) => `<tableColumn id="${i + 1}" name="${name}"/>`).join('')}</tableColumns></table>`;
	return loadXlsx(
		await miniPackage({
			sheets: [
				{
					name: 'Data',
					xml: ws(rows, '', '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'),
					rels: `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
				},
			],
			parts: { 'xl/tables/table1.xml': table },
			contentTypes:
				'<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
		}),
	);
}
/** Reads the actual saved table part so criteria are checked after serialization. */
async function tableXml(wb: Workbook) {
	const zip = await JSZip.loadAsync(await saveXlsx(wb));
	return (await zip.file('xl/tables/table1.xml')?.async('string')) ?? '';
}
/** Extracts the saved zero-based filter-column indexes. */
const filterIds = (xml: string) =>
	[...xml.matchAll(/<filterColumn[^>]*colId="(\d+)"/g)].map((m) => Number(m[1]));

describe('table filter identity after structural edits', () => {
	it('keeps the original filter on an unedited save', async () => {
		expect(filterIds(await tableXml(await filteredTable()))).toEqual([2]);
	});
	it('keeps the Amt filter on Amt when a middle column is inserted', async () => {
		const wb = await filteredTable();
		createEditSession(wb).insertColumns(0, 1, 1);
		expect(wb.sheets[0]?.tables[0]?.columns.map((c) => c.name)).toEqual([
			'Item',
			'Column1',
			'Qty',
			'Amt',
		]);
		expect(filterIds(await tableXml(wb))).toEqual([3]);
	});
	it('keeps the Amt filter when an earlier column is deleted', async () => {
		const wb = await filteredTable();
		createEditSession(wb).deleteColumns(0, 0, 1);
		expect(wb.sheets[0]?.tables[0]?.columns.map((c) => c.name)).toEqual(['Qty', 'Amt']);
		expect(filterIds(await tableXml(wb))).toEqual([1]);
	});
	it('removes the Qty filter when Qty itself is deleted', async () => {
		const wb = await filteredTable(1);
		createEditSession(wb).deleteColumns(0, 1, 1);
		expect(wb.sheets[0]?.tables[0]?.columns.map((c) => c.name)).toEqual(['Item', 'Amt']);
		expect(filterIds(await tableXml(wb))).toEqual([]);
	});
});

describe('source column identity', () => {
	it('keeps filters and column metadata through a header rename and insertion', async () => {
		const wb = await filteredTable();
		const s = createEditSession(wb);
		s.setCellValue(0, 0, 2, 'Revenue');
		s.insertColumns(0, 1, 1);
		const xml = await tableXml(wb);
		expect(filterIds(xml)).toEqual([3]);
		expect(xml).toContain('id="3" name="Revenue"');
		s.undo();
		expect(filterIds(await tableXml(wb))).toEqual([2]);
		s.redo();
		expect(filterIds(await tableXml(wb))).toEqual([3]);
	});
	it('does not transfer a removed filter to a replacement column of the same width', async () => {
		const wb = await filteredTable(1);
		const s = createEditSession(wb);
		s.deleteColumns(0, 1, 1);
		s.insertColumns(0, 1, 1);
		expect(filterIds(await tableXml(wb))).toEqual([]);
	});
	it('remaps a filter when resize removes the first column', async () => {
		const wb = await filteredTable();
		createEditSession(wb).resizeTable(0, 'Sales', parseRange('B1:C3')!);
		expect(filterIds(await tableXml(wb))).toEqual([1]);
	});
	it('keeps source identity when updateTable replaces column property objects', async () => {
		const wb = await filteredTable();
		const s = createEditSession(wb);
		s.updateTable(0, 'Sales', {
			columns: wb.sheets[0]!.tables[0]!.columns.map((column) => ({
				name: column.name === 'Amt' ? 'Revenue' : column.name,
			})),
		});
		expect(filterIds(await tableXml(wb))).toEqual([2]);
		s.insertColumns(0, 1, 1);
		expect(filterIds(await tableXml(wb))).toEqual([3]);
	});
	it('does not revive filters after all original columns have been replaced', async () => {
		const wb = await filteredTable();
		const s = createEditSession(wb);
		s.insertColumns(0, 1, 3);
		s.deleteColumns(0, 0, 1);
		s.deleteColumns(0, 3, 2);
		expect(wb.sheets[0]?.tables[0]?.columns).toHaveLength(3);
		expect(filterIds(await tableXml(wb))).toEqual([]);
	});
	it('retains the remapped filter after save, reload and a second insertion', async () => {
		const wb = await filteredTable();
		createEditSession(wb).insertColumns(0, 1, 1);
		const again = await loadXlsx(await saveXlsx(wb));
		createEditSession(again).insertColumns(0, 1, 1);
		expect(filterIds(await tableXml(again))).toEqual([4]);
	});
});

describe('partial cell shifts on a filtered table', () => {
	// Excel 16.0.20625: vertical shifts affecting a ListObject are refused while
	// its criteria are active, even when the criterion admits all or none of the rows.
	it.each([
		'<filters><filter val="20"/></filters>',
		'<customFilters><customFilter operator="greaterThanOrEqual" val="20"/></customFilters>',
		'<customFilters><customFilter operator="greaterThanOrEqual" val="100"/></customFilters>',
	])('preserves the workbook on refused vertical shifts with %s', async (criterion) => {
		const wb = await filteredTable(2, criterion);
		const s = createEditSession(wb, { recalc: false });
		const sheet = wb.sheets[0]!;
		const row = parseRange('A2:C2')!;
		const before = await saveXlsx(wb);
		expect(bandShiftAllowed(sheet, row, 'down')).toBe(false);
		expect(bandShiftAllowed(sheet, row, 'up')).toBe(false);
		expect(() => s.insertCellsShift(0, row, 'down')).toThrow(/filtered range/i);
		expect(() => s.deleteCellsShift(0, row, 'up')).toThrow(/filtered range/i);
		expect(s.canUndo()).toBe(false);
		expect(await saveXlsx(wb)).toEqual(before);
	});

	it('keeps whole-row and horizontal shifts and vertical shifts below the table available', async () => {
		const wb = await filteredTable();
		const sheet = wb.sheets[0]!;
		const s = createEditSession(wb);
		expect(bandShiftAllowed(sheet, parseRange('A4:C4')!, 'down')).toBe(true);
		s.insertCellsShift(0, parseRange('A4:C4')!, 'down');
		expect(bandShiftAllowed(sheet, parseRange('B1:B3')!, 'right')).toBe(true);
		s.insertCellsShift(0, parseRange('B1:B3')!, 'right');
		expect(getCell(sheet, 1, 2)?.value).toBe(2);
		expect(bandShiftAllowed(sheet, parseRange('2:2')!, 'down')).toBe(true);
		s.insertCellsShift(0, parseRange('2:2')!, 'down');
		expect(getCell(sheet, 2, 2)?.value).toBe(2);
	});

	it('allows vertical shifts after removing the column with the preserved custom criterion', async () => {
		const wb = await filteredTable(
			1,
			'<customFilters><customFilter operator="greaterThan" val="1"/></customFilters>',
		);
		const s = createEditSession(wb);
		const sheet = wb.sheets[0]!;
		const row = parseRange('A2:B2')!;
		s.deleteColumns(0, 1, 1);
		expect(bandShiftAllowed(sheet, row, 'down')).toBe(true);
		s.insertCellsShift(0, row, 'down');
		expect(getCell(sheet, 2, 1)?.value).toBe(20);
	});

	it('does not treat button-only markup as an active criterion', async () => {
		const wb = await filteredTable(2, '', true);
		const sheet = wb.sheets[0]!;
		const selection = parseRange('A2:C2')!;
		expect(bandShiftAllowed(sheet, selection, 'down')).toBe(true);
		createEditSession(wb).insertCellsShift(0, selection, 'down');
		expect(getCell(sheet, 2, 2)?.value).toBe(20);
	});
});

describe('horizontal cell shifts to the left of a table', () => {
	// Desktop Excel keeps the table and its filters intact when the selection spans
	// all table rows, even when it also contains rows above or below the table.
	it.each(['right', 'left'] as const)(
		'moves the complete filtered table on shift %s',
		async (direction) => {
			const wb = await filteredTable();
			const s = createEditSession(wb);
			s.insertRows(0, 0, 1);
			s.insertColumns(0, 0, 1);
			const range = parseRange('A1:A5')!;
			const sheet = wb.sheets[0]!;
			expect(bandShiftAllowed(sheet, range, direction)).toBe(true);
			if (direction === 'right') s.insertCellsShift(0, range, direction);
			else s.deleteCellsShift(0, range, direction);

			const again = await loadXlsx(await saveXlsx(wb));
			const result = again.sheets[0]!;
			const right = direction === 'right';
			expect(result.tables[0]?.range).toEqual(parseRange(right ? 'C2:E4' : 'A2:C4'));
			expect(getCell(result, 2, right ? 4 : 2)?.value).toBe(20);
			expect(filterIds(await tableXml(again))).toEqual([2]);
			expect(s.undo()).toBe(true);
			expect(sheet.tables[0]?.range).toEqual(parseRange('B2:D4'));
		},
	);

	it('still refuses shifts that reach only some table rows or delete a table column', async () => {
		const wb = await filteredTable();
		const s = createEditSession(wb);
		s.insertRows(0, 0, 1);
		s.insertColumns(0, 0, 1);
		const sheet = wb.sheets[0]!;
		for (const direction of ['right', 'left'] as const)
			expect(bandShiftAllowed(sheet, parseRange('A3:A5')!, direction)).toBe(false);
		expect(bandShiftAllowed(sheet, parseRange('A1:B5')!, 'left')).toBe(false);
	});
});
