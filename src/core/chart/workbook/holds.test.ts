import { describe, expect, it } from 'vitest';

import { createChartWorkbookFromRows } from './create';
import { chartRangeOnlyCells, chartWorkbookHolds } from './holds';
import { chartWorkbookCells, openEmbeddedPackage, worksheetPathsByName } from './writer';
import type { ChartWorkbookWrite } from './writer';

async function book(rows: (string | number | null)[][]) {
	const zip = await openEmbeddedPackage(await createChartWorkbookFromRows(rows));
	return { zip, paths: await worksheetPathsByName(zip) };
}

const ROWS = [
	[null, 'One'],
	['a', 1],
	['b', 2],
	['c', 3],
	['d', 4],
];

describe('chartWorkbookHolds', () => {
	it('holds a range over a whole column whose only cells are the points', async () => {
		const { zip, paths } = await book(ROWS);
		const write: ChartWorkbookWrite = {
			formula: 'Sheet1!$B$2:$B$1048576',
			isNumeric: true,
			cells: chartWorkbookCells(['1', '2', '3', '4']),
			cellCount: 1_048_575,
			only: true,
		};
		expect(await chartWorkbookHolds(zip, paths, write)).toBe(true);
		const fewer = { ...write, cells: chartWorkbookCells(['1', '2', '3']) };
		expect(await chartWorkbookHolds(zip, paths, fewer)).toBe(false);
		expect((await chartRangeOnlyCells(zip, paths, fewer))?.at(-1)).toEqual({
			index: 3,
			value: '',
		});
	});

	it('holds a cache over hidden rows when the cells show its points in order', async () => {
		const { zip, paths } = await book(ROWS);
		const write: ChartWorkbookWrite = {
			formula: 'Sheet1!$B$2:$B$5',
			isNumeric: true,
			cells: chartWorkbookCells(['1', '2', '4']),
			cellCount: 3,
			only: true,
		};
		expect(await chartWorkbookHolds(zip, paths, write)).toBe(true);
		const reordered = { ...write, cells: chartWorkbookCells(['2', '1', '4']) };
		expect(await chartWorkbookHolds(zip, paths, reordered)).toBe(false);
	});

	it('holds a text cell of a value range that the cache reads as 0', async () => {
		const { zip, paths } = await book([
			[null, 'One'],
			['a', 'n/a'],
			['b', 2],
		]);
		const write: ChartWorkbookWrite = {
			formula: 'Sheet1!$B$2:$B$3',
			isNumeric: true,
			cells: chartWorkbookCells(['0', '2']),
			cellCount: 2,
		};
		expect(await chartWorkbookHolds(zip, paths, write)).toBe(true);
	});
});
