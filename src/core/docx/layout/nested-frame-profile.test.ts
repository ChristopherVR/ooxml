import { expect, it } from 'vitest';
import { nestedFrameProfile } from './nested-frame-profile';
import type { LayoutTable, LayoutCellBorders } from './input';
const table = (borders?: LayoutCellBorders): LayoutTable => ({
	kind: 'table',
	id: 'nested',
	rows: [{ cells: [{ paragraphs: [], ...(borders ? { borders } : {}) }] }],
});
const edge = { widthPx: 4 / 3, style: 'solid' as const, color: '#FF0000' };
it('admits only measured shared-edge-consistent single-line border occupancy profiles', () => {
	const borders = { top: edge, right: edge, bottom: edge, left: edge };
	expect(nestedFrameProfile(table())).toEqual({ leftPx: 0, rightPx: 0, bottomPx: 0 });
	expect(nestedFrameProfile(table(borders))).toEqual({
		leftPx: 4 / 3,
		rightPx: 4 / 3,
		bottomPx: 4 / 3,
	});
	expect(nestedFrameProfile(table({ ...borders, right: { ...edge, widthPx: 2 } }))).toEqual({
		leftPx: 4 / 3,
		rightPx: 2,
		bottomPx: 4 / 3,
	});
	expect(
		nestedFrameProfile(table({ ...borders, top: { ...edge, style: 'dashed' } })),
	).toBeUndefined();
	expect(nestedFrameProfile(table({ top: edge }))).toBeUndefined();
});

it('takes the room of double vertical edges in a body table', () => {
	// Word 16 shifts a cell's text by half of a double edge, its three bands, as for a solid one.
	const double = { widthPx: 3, style: 'double' as const, color: '#000000', compound: [1, 1, 1] };
	const borders = { left: double, right: double };
	expect(nestedFrameProfile(table(borders), undefined, true)).toEqual({
		leftPx: 3,
		rightPx: 3,
		bottomPx: 0,
	});
});

it('takes the room of double edges in a nested table', () => {
	// Word 16 (modes 14 and 15) places the text of a nested table with double outside edges as with
	// solid ones of the same width; the fallback geometry put it 3.1 pt left and 2.4 pt short.
	const double = { widthPx: 3, style: 'double' as const, color: '#000000', compound: [1, 1, 1] };
	const borders = { top: double, right: double, bottom: double, left: double };
	expect(nestedFrameProfile(table(borders))).toEqual({ leftPx: 3, rightPx: 3, bottomPx: 3 });
});

it('takes the room of double vertical edges in a merged body table', () => {
	// Word 16 places the text of a table with a double left edge the same with a vertical merge or a
	// spanned cell as without (1 pt further right than the export placed it before).
	const double = { widthPx: 3, style: 'double' as const, color: '#000000', compound: [1, 1, 1] };
	const cell = { paragraphs: [], borders: { left: double, right: double } };
	for (const merge of [{ gridSpan: 2 }, { verticalMerge: 'restart' as const }]) {
		const merged = { ...table(), rows: [{ cells: [{ ...cell, ...merge }] }] };
		expect(nestedFrameProfile(merged, undefined, true)).toEqual({
			leftPx: 3,
			rightPx: 3,
			bottomPx: 0,
		});
		const withCompoundHorizontal = {
			...merged,
			rows: [
				{
					cells: [
						{
							...cell,
							...merge,
							borders: { ...cell.borders, bottom: double as import('./input').LayoutBorder },
						},
					],
				},
			],
		};
		// Word 16 (modes 14 and 15) places this cell's text as in the unmerged table with a double or a
		// thinThickSmallGap bottom too; the fallback put it 0.96 pt left and the next line 2.2 to 3 pt high.
		const room = { leftPx: 3, rightPx: 3, bottomPx: 3 };
		expect(nestedFrameProfile(withCompoundHorizontal, undefined, true)).toEqual(room);
		// Layout labels some compound styles (e.g. thinThickSmallGap) as 'solid'.
		withCompoundHorizontal.rows[0]!.cells[0]!.borders.bottom = { ...double, style: 'solid' };
		expect(nestedFrameProfile(withCompoundHorizontal, undefined, true)).toEqual(room);
	}
});

it('refuses conflicting shared edges and rows without grid positions', () => {
	const borders = { top: edge, right: edge, bottom: edge, left: edge };
	const cell = { paragraphs: [], xPx: 0, widthPx: 80, borders };
	const good: LayoutTable = {
		kind: 'table',
		id: 'nested',
		rows: [{ cells: [cell, { ...cell, xPx: 80 }] }],
	};
	expect(nestedFrameProfile(good)).toBeDefined();
	expect(
		nestedFrameProfile({
			...good,
			rows: [
				{
					cells: [
						cell,
						{ ...cell, xPx: 80, borders: { ...borders, left: { ...edge, widthPx: 2 } } },
					],
				},
			],
		}),
	).toBeUndefined();
	// Word 16 keeps the frame of a nested table whose rows split the grid differently.
	expect(
		nestedFrameProfile({ ...good, rows: [good.rows[0]!, { cells: [{ ...cell, widthPx: 160 }] }] }),
	).toBeDefined();
	expect(
		nestedFrameProfile({
			...good,
			rows: [
				good.rows[0]!,
				{
					cells: [
						{ ...cell, widthPx: 40 },
						{ ...cell, xPx: 40, widthPx: 120 },
					],
				},
			],
		}),
	).toBeDefined();
	// Without grid positions, every row keeps the cells of the row above.
	// Known positions must not hide a gap, an overlap or a different outer frame width.
	for (const xPx of [79, 81])
		expect(
			nestedFrameProfile({ ...good, rows: [good.rows[0]!, { cells: [cell, { ...cell, xPx }] }] }),
		).toBeUndefined();
	expect(
		nestedFrameProfile({ ...good, rows: [good.rows[0]!, { cells: [{ ...cell, widthPx: 161 }] }] }),
	).toBeUndefined();
	const { xPx: _x, ...unplaced } = cell;
	expect(
		nestedFrameProfile({ ...good, rows: [good.rows[0]!, { cells: [unplaced, unplaced] }] }),
	).toBeUndefined();
});

it('keeps the frame of a body table whose row extends past the row above', () => {
	// Word 16 (modes 14 and 15) sizes the rows of a bordered table as usual when one row fills a grid
	// column that the rows around it leave empty (gridAfter), 0.5 pt taller than without the frame.
	const borders = { top: edge, right: edge, bottom: edge, left: edge };
	const cell = { paragraphs: [], xPx: 0, widthPx: 80, borders };
	const short = { cells: [cell, { ...cell, xPx: 80 }] };
	const rows = [short, { cells: [...short.cells, { ...cell, xPx: 160 }] }, short];
	expect(nestedFrameProfile({ kind: 'table', id: 'body', rows }, undefined, true)).toBeDefined();
	expect(nestedFrameProfile({ kind: 'table', id: 'nested', rows })).toBeUndefined();
});

it('refuses border centers that would produce a negative painted cell width', () => {
	const borders = { top: edge, bottom: edge, left: edge, right: { ...edge, widthPx: 200 } };
	const following = { ...borders, left: borders.right, right: edge };
	expect(
		nestedFrameProfile({
			kind: 'table',
			id: 'nested',
			widthPx: 160,
			rows: [
				{
					cells: [
						{ paragraphs: [], widthPx: 80, borders },
						{ paragraphs: [], widthPx: 80, xPx: 80, borders: following },
					],
				},
			],
		}),
	).toBeUndefined();
});
