import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	bandShiftAllowed,
	createEditSession,
	createWorkbook,
	formatRange,
	getCell,
	parseRange,
	putCell,
	shiftUpDeletesRows,
} from '../index';

interface Case {
	name: string;
	at: string;
	band: string;
	was: number[];
	error: string | null;
	rows: Record<'C' | 'AA', number[]>;
	hidden: number[];
	tables: string[];
	pivots: string[];
	merges?: string[];
}

// Excel 16.0 build 20625 (record-xlsx-filter-shift-up-objects.ps1): the filter of B2:D7 hides rows 4
// and 6, and the sheet also holds a table, a PivotTable, a merge or an array formula in `at`.
const { cases } = JSON.parse(
	readFileSync(
		new URL('../__fixtures__/excel-filter-shift-up-objects.json', import.meta.url),
		'utf8',
	),
) as { cases: Case[] };
const range = (address: string) => parseRange(address)!;
/**
 * What differs from Excel: a refusal where it deletes a whole array formula or makes a data row the
 * header of a table, and a merge that is kept whole.
 */
const APART = ['array-whole', 'table-whole', 'table-filter-across', 'merge-selected'];

function setup({ name, at, was }: Case) {
	const workbook = createWorkbook({ sheets: ['Data', 'Source'] });
	const sheet = workbook.sheets[0]!;
	for (const col of [0, 1, 2, 3, 4, 26])
		for (let row = 1; row <= 15; row++)
			// Row 8 is empty but for AA, so that the filter ends at row 7.
			if (row !== 8 || col === 26) putCell(sheet, row - 1, col, { value: row });
	const session = createEditSession(workbook, { recalc: false });
	const table = (address: string, value?: string) => {
		session.createTable(0, range(address), true);
		if (value) sheet.tables[0]!.columns[0]!.filter = { values: [value] };
	};
	if (name.startsWith('table-filter')) table('B2:D7', 'Keep');
	else {
		sheet.autoFilter = { range: range('B2:D7'), columns: [{ offset: 0, values: ['Keep'] }] };
		if (/^(?:filtered-)?table/.test(name)) table(at, name.startsWith('filtered') ? 'x' : undefined);
	}
	for (const row of was) sheet.rowInfo.set(row - 1, { hidden: true, filteredOut: true });
	if (name.startsWith('header-hidden')) sheet.rowInfo.set(1, { hidden: true });
	if (name === 'collapsed')
		for (const row of [8, 9]) sheet.rowInfo.set(row, { hidden: true, outlineLevel: 1 });
	if (name.startsWith('merge')) sheet.merges.push(range(at));
	if (name.startsWith('array'))
		putCell(sheet, range(at).start.row, range(at).start.col, {
			value: 1,
			formula: 'ROW(A1:A4)',
			arrayRange: range(at),
		});
	if (name.startsWith('pivot')) {
		const source = workbook.sheets[1]!;
		for (const [row, values] of [
			['Name', 'Count'],
			['a', 1],
			['b', 2],
		].entries())
			for (const [col, value] of values.entries()) putCell(source, row, col, { value });
		session.createPivotTable(0, range(at).start, {
			source: 'Source!A1:B3',
			rowField: 'Name',
			valueField: 'Count',
		});
	}
	return { sheet, session };
}

const column = (sheet: ReturnType<typeof setup>['sheet'], col: number) =>
	Array.from({ length: 15 }, (_, row) => getCell(sheet, row, col)?.value ?? 0);
const hiddenRows = (sheet: ReturnType<typeof setup>['sheet']) =>
	[...sheet.rowInfo]
		.filter(([row, info]) => info.hidden && row < 15)
		.map(([row]) => row + 1)
		.sort((a, b) => a - b);

describe('Shift Up with active criteria and something else in the rows', () => {
	// Areas and protection are for the caller: `vba/run/excel-edits/cells.test.ts`.
	it.each(
		cases
			.filter(({ name }) => !/^(?:areas|protected)/.test(name) && !APART.includes(name))
			.map((c) => [`${c.name} at ${c.at || 'none'}, ${c.band}`, c] as const),
	)('does what Excel does: %s', (_label, c) => {
		const { sheet, session } = setup(c);
		const before = column(sheet, 26);
		const shift = () => session.deleteCellsShift(0, range(c.band), 'up');
		if (c.error) {
			expect(shift).toThrow();
			expect(column(sheet, 26)).toEqual(before);
			expect(hiddenRows(sheet)).toEqual(c.hidden);
			return;
		}
		expect(bandShiftAllowed(sheet, range(c.band), 'up')).toBe(true);
		const count = shiftUpDeletesRows(sheet, range(c.band));
		shift();
		expect(column(sheet, 26)).toEqual(c.rows.AA);
		expect(count).toBe(c.rows.AA.filter((row) => row === 0).length);
		expect(hiddenRows(sheet)).toEqual(c.hidden);
		expect(sheet.tables.map((table) => formatRange(table.range))).toEqual(c.tables);
		expect((sheet.pivotTables ?? []).map((pivot) => formatRange(pivot.location))).toEqual(c.pivots);
		if (c.merges) expect(sheet.merges.map(formatRange)).toEqual(c.merges);
		session.undo();
		expect(column(sheet, 26)).toEqual(before);
	});

	it('changes nothing where one of several rows to delete holds part of an array formula', () => {
		const { sheet, session } = setup({ ...cases[0]!, name: 'array', at: 'E5:E6', was: [4, 6] });
		const before = column(sheet, 26);
		expect(() => session.deleteCellsShift(0, range('C3:C5'), 'up')).toThrow(/array/);
		expect(column(sheet, 26)).toEqual(before);
		expect(session.canUndo()).toBe(false);
	});

	// Recorded from the same Excel with `Rows(...).Delete`: the first row of the sheet each row holds.
	it.each([
		['3:7', [1, 2, 4, 6, 8, 9], [3, 4]],
		['4:6', [1, 2, 3, 4, 6, 7], [4, 5]],
		['4:4', [1, 2, 3, 5, 6, 7], [5]],
		['3:12', [1, 2, 4, 6, 13, 14], [3, 4]],
		['2:5', [1, 4, 6, 7, 8, 9], []],
	] as const)('keeps the hidden rows when whole rows %s go', (rows, left, hidden) => {
		for (const name of ['sheet', 'table-filter']) {
			const { sheet, session } = setup({ ...cases[0]!, name, at: '', was: [4, 6] });
			const before = column(sheet, 26);
			const run = () => session.deleteCellsShift(0, range(rows), 'up');
			// A table keeps its header while rows of it stay.
			if (name === 'table-filter' && rows === '2:5') {
				expect(run).toThrow(/headers/);
				expect(column(sheet, 26)).toEqual(before);
				continue;
			}
			run();
			expect(column(sheet, 26).slice(0, 6)).toEqual(left);
			expect(hiddenRows(sheet)).toEqual(hidden);
			session.undo();
			expect(column(sheet, 26)).toEqual(before);
		}
	});

	it('takes every row it is given without criteria, hidden or not', () => {
		const { sheet, session } = setup({ ...cases[0]!, name: 'sheet', at: '', was: [4, 6] });
		delete sheet.autoFilter!.columns;
		session.deleteCellsShift(0, range('3:7'), 'up');
		expect(column(sheet, 26).slice(0, 4)).toEqual([1, 2, 8, 9]);
	});

	it('counts no whole rows without criteria, or for whole rows', () => {
		const { sheet } = setup(cases.find(({ name }) => name === 'collapsed')!);
		expect(shiftUpDeletesRows(sheet, range('C3:C6'))).toBe(2);
		expect(shiftUpDeletesRows(sheet, range('3:6'))).toBe(0);
		delete sheet.autoFilter!.columns;
		expect(shiftUpDeletesRows(sheet, range('C3:C6'))).toBe(0);
	});
});
