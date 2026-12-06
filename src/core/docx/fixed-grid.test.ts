import { describe, expect, it } from 'vitest';
import { fixedTableGrid } from './fixed-grid';
import type { Table, TableCell } from './model';
import { twips } from './units';

const cell = (width?: number, extra: Partial<TableCell> = {}): TableCell => ({
	paragraphs: [],
	...(width ? { widthTwips: twips(width) } : {}),
	...extra,
});
const fixed = (rows: TableCell[][], grid = [3120, 3120, 3120], extra: Partial<Table> = {}) =>
	fixedTableGrid({ grid: grid.map(twips), layout: 'fixed', rows, ...extra });

// Each case is a fixture in `__fixtures__/table-word-layout` measured from Word 16's PDF.
describe('fixedTableGrid', () => {
	it('s25: cells narrower than the grid set the columns', () => {
		expect(fixed([[cell(1800), cell(1800), cell(1800)]])).toEqual([1800, 1800, 1800]);
	});

	it('w01: each column takes its widest cell', () => {
		const rows = [1800, 3120, 2400].map((width) => [cell(width), cell(width), cell(width)]);
		expect(fixed(rows)).toEqual([3120, 3120, 3120]);
	});

	it('w04: a spanning cell widens its last column', () => {
		const rows = [
			[cell(1800), cell(1800), cell(1800)],
			[cell(4000, { gridSpan: 2 }), cell(1000)],
		];
		expect(fixed(rows)).toEqual([1800, 2200, 1800]);
	});

	it('w06/w08: unsized cells and merge continuations keep the grid', () => {
		expect(fixed([[cell(1800), cell(), cell(1800)]])).toEqual([1800, 3120, 1800]);
		const rows = [
			[cell(1800, { verticalMerge: 'restart' }), cell(1800), cell(1800)],
			[cell(3000, { verticalMerge: 'continue' }), cell(1800), cell(1800)],
		];
		expect(fixed(rows)).toEqual([1800, 1800, 1800]);
	});

	it('w05/w07: a table width or AutoFit keeps the grid', () => {
		const rows = [[cell(1800), cell(1800), cell(1800)]];
		expect(fixed(rows, undefined, { widthTwips: twips(9360) })).toEqual([3120, 3120, 3120]);
		expect(
			fixedTableGrid({ grid: [3120, 3120, 3120].map(twips), layout: 'autofit', rows }),
		).toEqual([3120, 3120, 3120]);
	});
});
