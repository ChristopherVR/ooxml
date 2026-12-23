// An icon rule of an older set with a threshold on another sheet: Excel keeps it only in the
// sheet's extension, where it stays as read and is drawn all the same.
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { parseRange } from '../address';
import { putCell } from '../cells';
import { shownConditionalFormats } from '../conditional-extensions';
import type { ConditionalRule } from '../model';
import { loadXlsx } from '../read/index';
import { CellViewCache } from '../ui/grid/view-cache';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const ID = '{11111111-2222-4333-8444-555555555555}';
const cfvo = (type: string, value: string) =>
	`<x14:cfvo type="${type}"><xm:f>${value}</xm:f></x14:cfvo>`;

/** 10, 50, 90 on Data with lights whose limits are 0, 40 and `Limits!A1` (80). */
async function lights(base?: ConditionalRule, sqref = 'A1:A3') {
	const source = createWorkbook({ sheets: ['Data', 'Limits'] });
	const data = source.sheets[0]!;
	[10, 50, 90].forEach((value, row) => putCell(data, row, 0, { value }));
	putCell(source.sheets[1]!, 0, 0, { value: 80 });
	if (base) data.conditionalFormats.push({ ranges: [parseRange('A1:A3')!], rules: [base] });
	data.preserved.set('extLst', [
		`<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}"><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="2" id="${ID}"><x14:iconSet iconSet="3TrafficLights1">${cfvo('percent', '0')}${cfvo('num', '40')}${cfvo('num', 'Limits!$A$1')}</x14:iconSet></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`,
	]);
	const workbook = await loadXlsx(await saveXlsx(source));
	const sheet = workbook.sheets[0]!;
	const edit = createEditSession(workbook, { autoRowHeight: false });
	const icons = (rows = [0, 1, 2]) => {
		const cache = new CellViewCache({
			workbook: () => workbook,
			sheet: () => sheet,
			sheetIndex: () => 0,
			session: () => edit,
		});
		return rows.map((row) => cache.get(row, 0)?.icon?.index);
	};
	return { workbook, sheet, edit, icons };
}
const sheetXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');

it('draws the icons and follows the cell of the other sheet', async () => {
	const { sheet, edit, icons } = await lights();
	// It stays as read: not a rule of the model.
	expect(sheet.conditionalFormats).toEqual([]);
	expect(icons()).toEqual([0, 1, 2]);
	edit.setCellValue(1, 0, 0, 95);
	expect(icons()).toEqual([0, 1, 1]);
	edit.undo();
	expect(icons()).toEqual([0, 1, 2]);
});

it('filters by the icons', async () => {
	const { sheet, edit } = await lights();
	edit.setAutoFilter(0, parseRange('A1:A3')!);
	edit.setFilterCriteria(0, 0, { icon: { iconSet: '3TrafficLights1', iconId: 2 } });
	expect([1, 2].map((row) => sheet.rowInfo.get(row)?.hidden === true)).toEqual([true, false]);
});

it('keeps the rule on save and moves it with rows and a renamed sheet', async () => {
	const { workbook, edit, icons } = await lights();
	const xml = await sheetXml(await saveXlsx(workbook));
	expect(xml.match(/<x14:cfRule /g)).toHaveLength(1);
	expect(xml).toContain('Limits!$A$1');
	edit.insertRows(0, 0, 1);
	edit.insertRows(1, 0, 1);
	expect(icons([0, 1, 2, 3])).toEqual([undefined, 0, 1, 2]);
	edit.renameSheet(1, 'Bounds');
	expect(icons([1, 2, 3])).toEqual([0, 1, 2]);
	const again = await loadXlsx(await saveXlsx(workbook));
	expect(shownConditionalFormats(again.sheets[0]!)).toMatchObject([
		{ rules: [{ thresholds: [{}, {}, { value: 'Bounds!$A$2' }] }] },
	]);
});

it('takes its place among the rules of the sheet', async () => {
	const thresholds = ['0', '20', '30'].map((value) => ({ type: 'num' as const, value }));
	const arrows: ConditionalRule = { type: 'iconSet', iconSet: '3Arrows', thresholds, priority: 1 };
	// The plain rule is above it, and only one icon shows.
	expect((await lights(arrows)).icons()).toEqual([0, 2, 2]);
	expect((await lights({ ...arrows, priority: 3 })).icons()).toEqual([0, 1, 2]);
});

it('shows nothing for a rule without a usable area', async () => {
	expect((await lights(undefined, 'nowhere')).icons()).toEqual([undefined, undefined, undefined]);
});
