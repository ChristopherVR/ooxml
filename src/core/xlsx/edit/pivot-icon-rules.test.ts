// The icon rules of a PivotTable stay in the sheet's extension as read. A sheet can have no other
// conditional format, and they still have to be drawn, filtered and sorted by.
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { putCell } from '../cells';
import { CellViewCache } from '../ui/grid/view-cache';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import { sortChoices } from './sort-choices';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const cfvo = (type: string, value: number) =>
	`<x14:cfvo type="${type}"><xm:f>${value}</xm:f></x14:cfvo>`;

function sheetOfReport() {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	['Amount', 90, 10, 50, 95].forEach((value, row) => putCell(sheet, row, 0, { value }));
	sheet.preserved.set('extLst', [
		`<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}"><x14:conditionalFormatting pivot="1"><x14:cfRule type="iconSet" priority="1"><x14:iconSet iconSet="3Arrows">${cfvo('percent', 0)}${cfvo('num', 40)}${cfvo('num', 80)}</x14:iconSet></x14:cfRule><xm:sqref>A2:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`,
	]);
	const edit = createEditSession(workbook, { autoRowHeight: false });
	return { workbook, sheet, edit };
}

const values = (sheet: ReturnType<typeof sheetOfReport>['sheet']) =>
	[1, 2, 3, 4].map((row) => sheet.rows.get(row)?.get(0)?.value);

describe('a sheet whose only conditional formats are the icons of a PivotTable', () => {
	it('draws them', () => {
		const { workbook, sheet, edit } = sheetOfReport();
		expect(sheet.conditionalFormats).toEqual([]);
		const cache = new CellViewCache({
			workbook: () => workbook,
			sheet: () => sheet,
			sheetIndex: () => 0,
			session: () => edit,
		});
		expect([1, 2, 3, 4].map((row) => cache.get(row, 0)?.icon?.index)).toEqual([2, 0, 1, 2]);
	});

	it('filters by them', () => {
		const { sheet, edit } = sheetOfReport();
		edit.setAutoFilter(0, parseRange('A1:A5')!);
		edit.setFilterCriteria(0, 0, { icon: { iconSet: '3Arrows', iconId: 2 } });
		expect([1, 2, 3, 4].map((row) => sheet.rowInfo.get(row)?.hidden === true)).toEqual([
			false,
			true,
			true,
			false,
		]);
	});

	it('offers them and sorts by them', () => {
		const { workbook, sheet, edit } = sheetOfReport();
		const range = parseRange('A1:A5')!;
		const { icons } = sortChoices(workbook, 0, () => null, range, 0, true);
		expect(icons.map(({ set, index }) => [set, index])).toEqual([
			['3Arrows', 0],
			['3Arrows', 1],
			['3Arrows', 2],
		]);
		edit.sort(0, range, [{ col: 0, sortOn: 'icon', icon: { set: '3Arrows', index: 0 } }], true);
		expect(values(sheet)[0]).toBe(10);
	});
});
