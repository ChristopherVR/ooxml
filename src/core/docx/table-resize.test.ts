// Moving a column border, against what Word 16 saved (__fixtures__/table-resize).
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import {
	columnEdgeTravel,
	moveColumnEdge,
	withRowHeight,
	type ColumnDragMode,
} from './table-resize';
import { signedTwips, twips } from './units';

type Cell = [width: number, span: number, merge: string];
interface Case {
	id: string;
	set: 'used' | 'held-out';
	layout: 'fixed' | 'autofit';
	edge: number;
	delta: number;
	mode: ColumnDragMode;
	grid: number[];
	rows: Cell[][];
	widthTwips?: number;
	widthFiftieths?: number;
	indentTwips?: number;
	alignment?: Table['alignment'];
	spacingTwips?: number;
	word: {
		grid: number[];
		widths: number[][];
		widthTwips?: number;
		widthFiftieths?: number;
		indentTwips?: number;
	};
}

const { cases } = JSON.parse(
	readFileSync(new URL('./__fixtures__/table-resize/word.json', import.meta.url), 'utf8'),
) as { cases: Case[] };

let serial = 0;
const cell = ([width, span, merge]: Cell): TableCell => ({
	paragraphs: [{ type: 'paragraph', id: `p${++serial}`, runs: [{ text: 'x' }] }],
	widthTwips: twips(width),
	...(span > 1 && { gridSpan: span }),
	...(merge && { verticalMerge: merge === '^' ? ('restart' as const) : ('continue' as const) }),
});
const table = (grid: number[], rows: Cell[][], rest: Partial<Table> = {}): Table => ({
	type: 'table',
	id: 't',
	grid: grid.map(twips),
	rows: rows.map((row) => row.map(cell)),
	...rest,
});
const tableOf = (c: Case): Table =>
	table(c.grid, c.rows, {
		layout: c.layout,
		...(c.widthTwips !== undefined && { widthTwips: twips(c.widthTwips) }),
		...(c.widthFiftieths !== undefined && { widthPercent: c.widthFiftieths / 5000 }),
		...(c.indentTwips !== undefined && { indentTwips: signedTwips(c.indentTwips) }),
		...(c.alignment && { alignment: c.alignment }),
		...(c.spacingTwips && {
			writtenProperties: { tblCellSpacing: { w: String(c.spacingTwips), type: 'dxa' } },
		}),
	});
const near = (a = 0, b = 0, room = 2) => Math.abs(a - b) <= room;
const widthsOf = (t: Table) => t.rows.map((row) => row.map((c) => Number(c.widthTwips)));

/** Cases that differ from Word, and why (see the fixture's README). */
const DIFFERENT = new Set([
	'71-13', // Ctrl+Shift with a spanning cell: Word evens each row's cells
	'71-60', // the same
	'71-79', // Word laid the indented AutoFit table out again
	'902-19', // Word laid the spaced AutoFit table out again
	'902-76', // the same
]);

describe('moving a column border as Word does', () => {
	it.each(cases)('$set $id: $mode at $edge by $delta', (c) => {
		const before = tableOf(c);
		const next =
			moveColumnEdge(before, { edge: c.edge, deltaTwips: c.delta, mode: c.mode })?.table ?? before;
		const agrees =
			(c.layout !== 'fixed' ||
				(next.grid?.length === c.word.grid.length &&
					next.grid.every((width, k) => near(width, c.word.grid[k])))) &&
			widthsOf(next).every((row, r) =>
				row.every((width, k) => near(width, c.word.widths[r]?.[k])),
			) &&
			near(next.widthTwips, c.word.widthTwips) &&
			near((next.widthPercent ?? 0) * 5000, c.word.widthFiftieths, 12) &&
			(c.alignment || near(next.indentTwips, c.word.indentTwips));
		expect(Boolean(agrees)).toBe(!DIFFERENT.has(c.id));
	});
});

describe('borders that only some rows have', () => {
	const uneven = () =>
		table(
			[2000, 1500, 500, 1800],
			[
				[
					[3500, 2, ''],
					[2300, 2, ''],
				],
				[
					[4000, 3, ''],
					[1800, 1, ''],
				],
				[
					[2000, 1, ''],
					[3800, 3, ''],
				],
			],
		);
	const spans = (t: Table) => t.rows.map((row) => row.map((c) => c.gridSpan ?? 1));

	it('moves past the border of another row and counts the spans again', () => {
		const moved = moveColumnEdge(uneven(), { edge: 2, deltaTwips: 900, mode: 'neighbour' });
		expect(moved).toMatchObject({ regridded: true, movedTwips: 900 });
		expect(moved?.table.grid).toEqual([2000, 2000, 400, 1400]);
		expect(spans(moved!.table)).toEqual([
			[3, 1],
			[2, 2],
			[1, 3],
		]);
		expect(widthsOf(moved!.table)).toEqual([
			[4400, 1400],
			[4000, 1800],
			[2000, 3800],
		]);
	});

	it('joins the border of another row that is near', () => {
		const move = { edge: 2, deltaTwips: 480, mode: 'neighbour', snapTwips: 45 } as const;
		expect(columnEdgeTravel(uneven(), move)).toBe(500);
		expect(moveColumnEdge(uneven(), move)?.table.grid).toEqual([2000, 2000, 1800]);
	});

	it('stops before the border of another row where the spans must stay', () => {
		const moved = moveColumnEdge(uneven(), {
			edge: 2,
			deltaTwips: 900,
			mode: 'neighbour',
			keepGrid: true,
		});
		expect(moved).toMatchObject({ regridded: false, movedTwips: 499 });
		expect(spans(moved!.table)).toEqual(spans(uneven()));
	});

	it('keeps vertical merges in line and names the width of a gap again', () => {
		const merged = table(
			[1000, 1000, 1000],
			[
				[
					[1000, 1, ''],
					[1000, 1, '^'],
					[1000, 1, ''],
				],
				[
					[1000, 1, ''],
					[1000, 1, '|'],
				],
			],
			{ rowProperties: [{}, { gridAfter: 1, widthAfterTwips: twips(1000) }] },
		);
		const moved = moveColumnEdge(merged, { edge: 2, deltaTwips: 300, mode: 'neighbour' });
		expect(widthsOf(moved!.table)).toEqual([
			[1000, 1300, 700],
			[1000, 1300],
		]);
		expect(moved?.table.rowProperties?.[1]).toEqual({ gridAfter: 1, widthAfterTwips: 700 });
	});
});

it('never makes a cell narrower than asked, nor wider than its neighbour has room', () => {
	const plain = table(
		[1000, 1000],
		[
			[
				[1000, 1, ''],
				[1000, 1, ''],
			],
		],
	);
	const travel = (deltaTwips: number, mode: ColumnDragMode) =>
		columnEdgeTravel(plain, { edge: 1, deltaTwips, mode, minTwips: 276 });
	expect(travel(-5000, 'neighbour')).toBe(-724);
	expect(travel(5000, 'neighbour')).toBe(724);
	expect(travel(5000, 'table')).toBe(5000);
	expect(travel(1e9, 'table')).toBeLessThanOrEqual(31680);
	expect(columnEdgeTravel(plain, { edge: 9, deltaTwips: 1, mode: 'table' })).toBeUndefined();
	expect(moveColumnEdge(plain, { edge: 1, deltaTwips: 0, mode: 'table' })).toBeUndefined();
});

it('gives a row a minimum height, and keeps an exact one exact', () => {
	expect(withRowHeight({ header: true }, 500.4)).toEqual({
		header: true,
		heightTwips: 500,
		heightRule: 'atLeast',
	});
	expect(withRowHeight({ heightRule: 'exact' }, 0)).toEqual({
		heightTwips: 1,
		heightRule: 'exact',
	});
	expect(withRowHeight(null, 1e9).heightTwips).toBe(31680);
});
