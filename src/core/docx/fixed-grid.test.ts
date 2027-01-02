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

	it('counts the columns a w:gridBefore leaves empty as a cell without a width', () => {
		const rows = [
			[cell(1800), cell(1800), cell(1800)],
			[cell(2400), cell(2400)],
		];
		const rowProperties = [{}, { gridBefore: 1 }];
		expect(fixed(rows, undefined, { rowProperties })).toEqual([3120, 2400, 2400]);
		const shares = [[cell(1800), cell(2400), cell(3000)], [cell(undefined, { widthPercent: 0.2 })]];
		const offset = { rowProperties: [{}, { gridBefore: 2 }] };
		// Word 16: 3209, 4279 and 1872 twips, in a text column without the table's outer strokes.
		expect(fixed(shares, [1800, 2400, 3000], offset)).toEqual([3207, 4275, 1870]);
	});

	it('leaves out cells past the end of the grid', () => {
		const rows = [[cell(1800), cell(1800), cell(1800), cell(900), cell(900, { gridSpan: 9 })]];
		expect(fixed(rows)).toEqual([1800, 1800, 1800]);
	});

	it('fits the widths of the cells to a width of the table that they do not add up to', () => {
		const own = { widthTwips: twips(2500) };
		const grid = [1000, 3000, 3000, 3000];
		// Each column gives in proportion to what it has over its margins and 20 twips.
		expect(fixed([[cell(200), cell(3500), cell(1000), cell(200)]], grid, own)).toEqual([
			236, 1497, 531, 236,
		]);
		expect(fixed([[cell(800), cell(1000)]], [1500, 300], { widthTwips: twips(6000) })).toEqual([
			2667, 3333,
		]);
	});

	it('takes the widest of a cell and the grid column of a cell without a width', () => {
		const rows = [
			[cell(1800), cell(), cell(1800)],
			[cell(), cell(2000), cell(1800)],
		];
		expect(fixed(rows)).toEqual([3120, 3120, 1800]);
	});

	it('leaves a narrow column that only a gap covers as it is, and a narrow cell not', () => {
		const rows = [[cell(2000), cell(2000)], [cell(4015, { gridSpan: 3 })]];
		const rowProperties = [{ gridBefore: 1, widthBeforeTwips: twips(15) }, {}];
		expect(fixed(rows, [15, 2000, 2000], { rowProperties })).toEqual([15, 2000, 2000]);
		expect(fixed([[cell(2000), cell(15), cell(2000)]], [2000, 15, 2000])).toEqual([
			2000, 236, 2000,
		]);
	});

	describe('percentage cell widths', () => {
		const pct = (...values: number[]) =>
			values.map((value) => cell(undefined, { widthPercent: value }));
		const grid = [1800, 2400, 3000];
		const near = (actual: readonly number[] | undefined, expected: number[]) => {
			expect(actual).toHaveLength(expected.length);
			actual!.forEach((width, index) =>
				expect(Math.abs(width - expected[index]!)).toBeLessThanOrEqual(4),
			);
		};

		it('w03/w10/w12: a table sized only by percentages makes its smallest share 236 twips', () => {
			near(fixed([pct(0.2, 0.2, 0.2)], grid), [394, 394, 394]);
			near(fixed([pct(0.1, 0.1, 0.1)], grid), [788, 786, 786]);
			near(fixed([pct(0.1, 0.2, 0.5)], grid), [296, 590, 1474]);
		});

		it('w11/w20/w22: no column is narrower than both cell margins and 20 twips', () => {
			near(fixed([pct(0.4, 0.4, 0.4)], grid), [236, 236, 236]);
			near(fixed([pct(1, 1, 1)], grid), [236, 236, 236]);
			const margins = { left: twips(360), right: twips(360) };
			near(fixed([pct(1, 1, 1)], grid, { cellMargins: margins }), [740, 740, 740]);
		});

		it('w13/w16/w26: a table width shares out, growing short shares and cutting long ones', () => {
			const own = { widthTwips: twips(7200) };
			near(fixed([pct(0.2, 0.2, 0.2)], grid, own), [2400, 2400, 2400]);
			near(fixed([pct(0.1, 0.2, 0.5)], grid, own), [900, 1800, 4500]);
			near(fixed([pct(0.4, 0.4, 0.4)], grid, own), [2880, 2880, 1440]);
		});

		it('w14/w15: a percentage table width is of the text column less the outer strokes', () => {
			near(fixed([pct(0.2, 0.2, 0.2)], grid, { widthPercent: 1 }), [3117, 3117, 3117]);
			near(fixed([pct(0.2, 0.2, 0.2)], grid, { widthPercent: 0.5 }), [1558, 1558, 1558]);
		});

		it('keeps an over-wide fixed grid that matches its percentage cell widths', () => {
			// The saved column starts in Word's PDF for tdf164907_rowHeightAtLeast.docx.
			const grid = [1577, 1516, 9787, 1526, 1523];
			expect(
				fixed([pct(0.099, 0.0952, 0.6144, 0.0958, 0.0956)], grid, { widthPercent: 1.0202 }),
			).toEqual(grid);
		});

		it('w19/w27: columns in twips keep their width unless the shares leave no room', () => {
			near(
				fixed([[cell(undefined, { widthPercent: 0.2 }), cell(2400), cell(3000)]], grid),
				[1350, 2400, 3000],
			);
			near(
				fixed(
					[
						[
							cell(undefined, { widthPercent: 0.6 }),
							cell(undefined, { widthPercent: 0.6 }),
							cell(2400),
						],
					],
					grid,
				),
				[5470, 3646, 236],
			);
		});

		it('w25: each column takes its widest share across the rows', () => {
			near(fixed([pct(0.1, 0.2, 0.5), pct(0.5, 0.2, 0.1)], grid), [590, 236, 354]);
		});
	});
});
