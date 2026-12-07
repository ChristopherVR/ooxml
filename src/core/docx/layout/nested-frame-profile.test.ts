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

it('keeps merged body tables with double vertical edges on fallback geometry', () => {
	const double = { widthPx: 3, style: 'double' as const, color: '#000000', compound: [1, 1, 1] };
	const cell = { paragraphs: [], borders: { left: double, right: double } };
	for (const merge of [{ gridSpan: 2 }, { verticalMerge: 'restart' as const }]) {
		const merged = { ...table(), rows: [{ cells: [{ ...cell, ...merge }] }] };
		expect(nestedFrameProfile(merged, undefined, true)).toBeUndefined();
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
	const { xPx: _x, ...unplaced } = cell;
	expect(
		nestedFrameProfile({ ...good, rows: [good.rows[0]!, { cells: [unplaced, unplaced] }] }),
	).toBeUndefined();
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
