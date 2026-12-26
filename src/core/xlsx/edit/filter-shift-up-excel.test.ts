import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	bandShiftAllowed,
	createEditSession,
	createWorkbook,
	getCell,
	loadXlsx,
	parseRange,
	putCell,
	saveXlsx,
} from '../index';

interface Case {
	top: number;
	state: string;
	manual: number[];
	band: string;
	was: number[];
	error: string | null;
	stored: string;
	rows: number[];
	hidden: number[];
}

// Excel 16.0 build 20625 (record-xlsx-filter-shift-up.ps1): six filter rows in B:D from row `top`,
// `was` the hidden rows before and `rows` the rows that came to rows 1 to 15, across the sheet.
const fixture = JSON.parse(
	readFileSync(new URL('../__fixtures__/excel-filter-shift-up.json', import.meta.url), 'utf8'),
) as { cases: Case[] };
const COLUMNS = [0, 1, 2, 3, 4, 26];

function range(address: string) {
	const result = parseRange(address);
	if (!result) throw new Error(`Invalid test range: ${address}`);
	return result;
}

function workbookOf(c: Case) {
	const workbook = createWorkbook({ sheets: ['Data'] });
	const sheet = workbook.sheets[0]!;
	for (const col of COLUMNS)
		for (let row = 1; row <= 15; row++) putCell(sheet, row - 1, col, { value: row });
	sheet.autoFilter = {
		range: range(`B${c.top}:D${c.top + 5}`),
		columns: [{ offset: 0, values: ['Keep'] }],
	};
	for (const row of c.was)
		sheet.rowInfo.set(row - 1, {
			hidden: true,
			...(c.manual.includes(row) ? { manuallyHidden: true } : { filteredOut: true }),
		});
	return { workbook, sheet };
}

describe('Shift Up on a sheet with active filter criteria', () => {
	it.each([
		'all-shown',
		'some-hidden',
		'last-hidden',
		'body-hidden',
		'manual-below',
		'manual-inside',
	])('deletes the rows Excel deletes, past, below and above the filter: %s', async (state) => {
		const cases = fixture.cases.filter((c) => c.state === state);
		expect(cases).toHaveLength(27);
		for (const c of cases) {
			const name = `${c.band}, filter from row ${c.top}`;
			const { workbook, sheet } = workbookOf(c);
			const session = createEditSession(workbook, { recalc: false });
			const shift = () => session.deleteCellsShift(0, range(c.band), 'up');
			expect(bandShiftAllowed(sheet, range(c.band), 'up'), name).toBe(!c.error);
			if (c.error) expect(shift, name).toThrow(/filtered range/i);
			else shift();
			const saved = (await loadXlsx(await saveXlsx(workbook))).sheets[0]!;
			expect(saved.autoFilter?.range, name).toEqual(range(c.stored));
			for (const col of COLUMNS)
				expect(
					c.rows.map((_, row) => getCell(saved, row, col)?.value ?? 0),
					name,
				).toEqual(c.rows);
			const hidden = [...saved.rowInfo].filter(([row, info]) => info.hidden && row < 15);
			expect(
				hidden.map(([row]) => row + 1).sort((a, b) => a - b),
				name,
			).toEqual(c.hidden);
		}
	});

	it('undoes a delete that ran past the last row of the filter', () => {
		const c = fixture.cases.find((x) => x.state === 'some-hidden' && x.band === 'C5:C9')!;
		const { workbook, sheet } = workbookOf(c);
		const session = createEditSession(workbook, { recalc: false });
		session.deleteCellsShift(0, range(c.band), 'up');
		expect(getCell(sheet, 4, 26)?.value).toBe(6);
		session.undo();
		expect(sheet.autoFilter?.range).toEqual(range('B2:D7'));
		expect(COLUMNS.map((col) => getCell(sheet, 8, col)?.value)).toEqual([9, 9, 9, 9, 9, 9]);
		expect([...sheet.rowInfo].filter(([, row]) => row.hidden).map(([row]) => row + 1)).toEqual([
			4, 6,
		]);
	});
});
