import { describe, expect, it } from 'vitest';
import { csvToWorkbook } from '../load/csv';
import { createEditSession } from '../edit/session';
import { createWorkbook } from '../workbook';
import { getCell } from '../cells';
import { GetDataError, importAsTable, importHostTable } from './get-data';

describe('Get Data into a new sheet', () => {
	it('imports a CSV as a table on a new sheet and undoes in one step', () => {
		const wb = createWorkbook({ sheets: ['Main'] });
		const s = createEditSession(wb);
		const csv = csvToWorkbook('Name,Qty,Day\nAnn,3,2024-01-05\nBob,4,2024-02-01\n', {
			sheetName: 'people',
		});
		const result = importAsTable(s, csv);
		expect(wb.sheets.map((x) => x.name)).toEqual(['Main', 'people']);
		expect(result.range).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } });
		expect(result.table.headerRow).toBe(true);
		expect(result.table.columns.map((c) => c.name)).toEqual(['Name', 'Qty', 'Day']);
		const sheet = wb.sheets[1]!;
		expect(getCell(sheet, 1, 0)?.value).toBe('Ann');
		expect(getCell(sheet, 2, 1)?.value).toBe(4);
		expect(typeof getCell(sheet, 1, 2)?.value).toBe('number');
		s.undo();
		expect(wb.sheets.map((x) => x.name)).toEqual(['Main']);
	});

	it('imports values only, never formulas, and picks a free sheet name', () => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const s = createEditSession(wb);
		const source = createWorkbook({ sheets: ['Data'] });
		const ss = createEditSession(source);
		ss.setCellInput(0, 0, 0, 'A');
		ss.setCellInput(0, 1, 0, '=1+2');
		importAsTable(s, source);
		expect(wb.sheets.map((x) => x.name)).toEqual(['Data', 'Data 2']);
		const cell = getCell(wb.sheets[1]!, 1, 0);
		expect(cell?.value).toBe(3);
		expect(cell?.formula).toBeUndefined();
	});

	it('refuses an empty file', () => {
		const s = createEditSession(createWorkbook());
		expect(() => importAsTable(s, createWorkbook())).toThrow(GetDataError);
	});
});

describe('Get Data from a host', () => {
	it('adds the returned rows as a table of plain values and undoes in one step', () => {
		const wb = createWorkbook({ sheets: ['Main'] });
		const s = createEditSession(wb);
		const result = importHostTable(s, {
			name: 'Orders: 2026',
			columns: ['Item', 'Item', ''],
			rows: [
				['Nut', 20, true],
				['=1+1', Number.NaN, null],
			],
		});
		expect(wb.sheets.map((x) => x.name)).toEqual(['Main', 'Orders  2026']);
		expect(result.table.columns.map((c) => c.name)).toEqual(['Item', 'Item2', 'Column3']);
		expect(result.truncated).toBe(true);
		const sheet = wb.sheets[1]!;
		expect(getCell(sheet, 1, 1)?.value).toBe(20);
		expect(getCell(sheet, 2, 0)?.value).toBe('=1+1');
		expect(getCell(sheet, 2, 0)?.formula).toBeUndefined();
		expect(getCell(sheet, 2, 1)?.value ?? null).toBeNull();
		s.undo();
		expect(wb.sheets.map((x) => x.name)).toEqual(['Main']);
	});

	it('names missing headers, keeps one data row and refuses an empty answer', () => {
		const wb = createWorkbook({ sheets: ['Main'] });
		const s = createEditSession(wb);
		expect(importHostTable(s, { rows: [[1, 2]] }).table.columns.map((c) => c.name)).toEqual([
			'Column1',
			'Column2',
		]);
		expect(importHostTable(s, { columns: ['Only'], rows: [] }).range.end).toEqual({
			row: 1,
			col: 0,
		});
		expect(() => importHostTable(s, { rows: [] })).toThrow(GetDataError);
		expect(() => importHostTable(s, { rows: 'x' as never })).toThrow(GetDataError);
		expect(wb.sheets).toHaveLength(3);
	});

	it('keeps repeated long headers within the length of a column name', () => {
		const s = createEditSession(createWorkbook({ sheets: ['Main'] }));
		const long = 'x'.repeat(255);
		const result = importHostTable(s, { columns: [long, long, long], rows: [[1, 2, 3]] });
		const names = result.table.columns.map((c) => c.name);
		expect(names.map((name) => name.length)).toEqual([255, 255, 255]);
		expect(new Set(names).size).toBe(3);
	});

	it('takes a header a host left empty or numeric', () => {
		const s = createEditSession(createWorkbook({ sheets: ['Main'] }));
		const columns = [null, 2024, {}] as unknown as string[];
		const result = importHostTable(s, { columns, rows: [[1, 2, 3]] });
		expect(result.table.columns.map((c) => c.name)).toEqual(['Column1', '2024', 'Column3']);
	});
});

describe('Get Data sheet names', () => {
	it('drops apostrophes around the source name in linear time', () => {
		const wb = createWorkbook({ sheets: ['Main'] });
		importAsTable(createEditSession(wb), csvToWorkbook('A\n1\n', { sheetName: "''people''" }));
		expect(wb.sheets[1]?.name).toBe('people');
		const started = performance.now();
		importAsTable(
			createEditSession(createWorkbook({ sheets: ['Main'] })),
			csvToWorkbook('A\n1\n', { sheetName: `a${"'".repeat(100_000)}b` }),
		);
		expect(performance.now() - started).toBeLessThan(2000);
	});
});
