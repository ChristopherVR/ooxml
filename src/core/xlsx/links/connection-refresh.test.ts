import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { getCell } from '../cells';
import { queryTargets } from './query-targets';
import { applyConnectionData } from './session-api';

// Excel wrote this: a text query table "people" at A1:B3 (header row, two data rows).
const load = () =>
	loadXlsx(
		readFileSync(
			path.join(import.meta.dirname, '..', '__fixtures__', 'excel-connection-text-query.xlsx'),
		),
	);

const grid = (wb: Awaited<ReturnType<typeof load>>, rows: number, cols: number) =>
	Array.from({ length: rows }, (_, r) =>
		Array.from({ length: cols }, (_, c) => getCell(wb.sheets[0]!, r, c)?.value ?? null),
	);

describe('refreshing a query table', () => {
	it('finds the range the query table fills and its Excel properties', async () => {
		const wb = await load();
		expect(queryTargets(wb, 1)).toEqual([
			expect.objectContaining({
				name: 'people',
				sheet: 0,
				headers: true,
				fillFormulas: true,
				preserveFormatting: false,
				growShrink: 'insertDelete',
				range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
			}),
		]);
	});

	it('writes headers and rows, grows the range, saves and undoes', async () => {
		const wb = await load();
		const s = createEditSession(wb);
		const [outcome] = applyConnectionData(s, 1, {
			columns: ['Name', 'Age'],
			rows: [
				['Ann', 31],
				['Bob', 42],
				['Cy', 5],
				['Di', null],
			],
		});
		expect(outcome).toMatchObject({ rows: 4, columns: 2, truncated: false });
		expect(grid(wb, 5, 2)).toEqual([
			['Name', 'Age'],
			['Ann', 31],
			['Bob', 42],
			['Cy', 5],
			['Di', null],
		]);
		expect(wb.definedNames[0]?.formula).toBe('Sheet1!$A$1:$B$5');
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.definedNames[0]?.formula).toBe('Sheet1!$A$1:$B$5');
		s.undo();
		expect(grid(wb, 4, 2)).toEqual([
			['Name', 'Age'],
			['Ann', 31],
			['Bob', 42],
			[null, null],
		]);
		expect(wb.definedNames[0]?.formula).toBe('Sheet1!$A$1:$B$3');
	});

	it('clears cells the shrunken result no longer covers', async () => {
		const wb = await load();
		const s = createEditSession(wb);
		applyConnectionData(s, 1, { columns: ['Name', 'Age'], rows: [['Zed', 1]] });
		expect(grid(wb, 3, 2)).toEqual([
			['Name', 'Age'],
			['Zed', 1],
			[null, null],
		]);
		expect(wb.definedNames[0]?.formula).toBe('Sheet1!$A$1:$B$2');
	});

	it('inserts room for a grown result in insert mode, keeping the cells below', async () => {
		const wb = await load();
		const s = createEditSession(wb);
		s.setCellInput(0, 3, 0, 'keep me');
		applyConnectionData(s, 1, {
			columns: ['Name', 'Age'],
			rows: [
				['a', 1],
				['b', 2],
				['c', 3],
			],
		});
		expect(getCell(wb.sheets[0]!, 3, 0)?.value).toBe('c');
		expect(getCell(wb.sheets[0]!, 4, 0)?.value).toBe('keep me');
	});

	it('refuses to overwrite data outside the query table in overwrite mode', async () => {
		const zip = await JSZip.loadAsync(
			readFileSync(
				path.join(import.meta.dirname, '..', '__fixtures__', 'excel-connection-text-query.xlsx'),
			),
		);
		const part = 'xl/queryTables/queryTable1.xml';
		const xml = await zip.file(part)!.async('string');
		zip.file(part, xml.replace('<queryTable ', '<queryTable growShrinkType="overwriteClear" '));
		const wb = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const s = createEditSession(wb);
		s.setCellInput(0, 3, 0, 'keep me');
		expect(() =>
			applyConnectionData(s, 1, {
				columns: ['Name', 'Age'],
				rows: [
					['a', 1],
					['b', 2],
					['c', 3],
				],
			}),
		).toThrow('would overwrite cells outside');
		expect(getCell(wb.sheets[0]!, 3, 0)?.value).toBe('keep me');
		expect(getCell(wb.sheets[0]!, 1, 0)?.value).toBe('Ann');
	});

	it('keeps provider text as values, never formulas, and bounds odd numbers', async () => {
		const wb = await load();
		const s = createEditSession(wb);
		applyConnectionData(s, 1, {
			columns: ['Name', 'Age'],
			rows: [['=HYPERLINK("http://x")', Number.POSITIVE_INFINITY]],
		});
		const cell = getCell(wb.sheets[0]!, 1, 0);
		expect(cell?.value).toBe('=HYPERLINK("http://x")');
		expect(cell?.formula).toBeUndefined();
		expect(getCell(wb.sheets[0]!, 1, 1)?.value).toBeNull();
	});

	it('says so when no query table uses the connection', async () => {
		const wb = await load();
		const s = createEditSession(wb);
		expect(() => applyConnectionData(s, 7, { rows: [[1]] })).toThrow('No query table');
	});
});
