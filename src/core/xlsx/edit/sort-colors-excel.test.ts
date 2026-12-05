import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import { createEditSession } from './session';
import { keysOfSortState } from './sort-reapply';

// Excel 16's Data > Sort on cell colour, font colour and conditional-format icon, recorded by
// scripts/office/xlsx/record-xlsx-sort-colors.ps1: every sheet but `Data` is a copy Excel sorted
// (its sortState saved with it), and the JSON lists the IDs of column A in Excel's order.
const fixtures = path.join(import.meta.dirname, '..', '__fixtures__');
const bytes = () => new Uint8Array(readFileSync(path.join(fixtures, 'excel-sort-colors.xlsx')));
const expected = JSON.parse(
	readFileSync(path.join(fixtures, 'excel-sort-colors.json'), 'utf8'),
) as { orders: Record<string, number[]> };
const ROWS = 12;

const ids = (wb: Workbook, s: number) =>
	Array.from({ length: ROWS }, (_v, i) => getCell(wb.sheets[s]!, i + 1, 0)?.value);

/** Puts the sheet back in ID order (sorting by ID), then runs Data > Reapply on its saved sort. */
function resort(wb: Workbook, s: number): void {
	const session = createEditSession(wb, { recalc: false });
	const sheet = wb.sheets[s]!;
	const saved = structuredClone(sheet.sortState)!;
	session.sort(s, parseRange('A1:D13')!, [{ col: 0 }], true);
	expect(ids(wb, s)).toEqual(Array.from({ length: ROWS }, (_v, i) => i + 1));
	sheet.sortState = saved;
	session.reapplyFilter(s);
}

describe('sort by colour and icon against Excel 16', () => {
	const cases = Object.keys(expected.orders);

	it('reads every saved colour and icon level', async () => {
		const wb = await loadXlsx(bytes());
		expect(cases.length).toBe(wb.sheets.length - 1);
		const levels = wb.sheets.slice(1).map((sheet) => keysOfSortState(wb, sheet.sortState!));
		expect(levels[0]).toEqual([{ col: 1, sortOn: 'cellColor', color: '#FF0000' }]);
		expect(levels[1]).toEqual([
			{ col: 1, sortOn: 'cellColor', color: '#FFFF00', descending: true },
		]);
		expect(levels[5]).toEqual([
			{ col: 3, sortOn: 'icon', icon: { set: '3TrafficLights1', index: 2 } },
		]);
	});

	it.each(cases)('%s gives the rows in the order Excel gave them', async (name) => {
		const wb = await loadXlsx(bytes());
		const s = wb.sheets.findIndex((sheet) => sheet.name === name);
		expect(ids(wb, s)).toEqual(expected.orders[name]);
		resort(wb, s);
		expect(ids(wb, s)).toEqual(expected.orders[name]);
	});

	it('saves the colour and icon levels as Excel wrote them', async () => {
		const wb = await loadXlsx(bytes());
		const back = await loadXlsx(await saveXlsx(wb));
		for (const sheet of back.sheets.slice(1)) {
			const source = wb.sheets.find((s) => s.name === sheet.name)!;
			expect(keysOfSortState(back, sheet.sortState!), sheet.name).toEqual(
				keysOfSortState(wb, source.sortState!),
			);
		}
	});
});
