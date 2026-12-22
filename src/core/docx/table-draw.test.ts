import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import { drawTableLine, drawnTableBox } from './table-draw';
import { eraseTableEdge, eraseTableEdges } from './table-erase';
import type { IdFactory } from './table-structure-cells';
import { twips } from './units';

let serial = 0;
const newId: IdFactory = () => `new-${++serial}`;

const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({
	paragraphs: [{ type: 'paragraph', id: `p-${text || ++serial}`, runs: [{ text }] }],
	...extra,
});

const plain = (rows: number, columns: number, width = 1440): Table => ({
	type: 'table',
	id: 't',
	grid: Array.from({ length: columns }, () => twips(width)),
	rows: Array.from({ length: rows }, (_, r) =>
		Array.from({ length: columns }, (_, c) => cell(`r${r}c${c}`)),
	),
});

/** Each row as `text:span` strings, `^` for a merge start and `|` for a continuation. */
const shape = (table: Table) =>
	table.rows.map((row) =>
		row.map(
			(c) =>
				`${c.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('/')}:${c.gridSpan ?? 1}${
					c.verticalMerge === 'restart' ? '^' : c.verticalMerge === 'continue' ? '|' : ''
				}`,
		),
	);

describe('drawTableLine', () => {
	it('splits a cell with a vertical line, cutting the grid column under it', () => {
		const result = drawTableLine(
			plain(2, 2),
			{ orientation: 'vertical', row: 0, index: 0, fraction: 0.25 },
			newId,
		);
		expect(result?.grid).toEqual([360, 1080, 1440]);
		expect(shape(result!)).toEqual([
			['r0c0:1', ':1', 'r0c1:1'],
			['r1c0:2', 'r1c1:1'],
		]);
		expect(tableGrid(result!)).toBeDefined();
	});

	it('snaps a vertical line to a column boundary inside a merged cell', () => {
		const table = plain(2, 2);
		table.rows[0] = [cell('wide', { gridSpan: 2 })];
		const result = drawTableLine(
			table,
			{ orientation: 'vertical', row: 0, index: 0, fraction: 0.51 },
			newId,
		);
		expect(result?.grid).toEqual([1440, 1440]);
		expect(shape(result!)[0]).toEqual(['wide:1', ':1']);
	});

	it('refuses a line drawn at the very edge of a cell', () => {
		expect(
			drawTableLine(
				plain(1, 1),
				{ orientation: 'vertical', row: 0, index: 0, fraction: 0.01 },
				newId,
			),
		).toBeUndefined();
	});

	it('builds an even grid from the default width when the table has none', () => {
		const table = plain(1, 2);
		delete table.grid;
		const result = drawTableLine(
			table,
			{ orientation: 'vertical', row: 0, index: 1, fraction: 0.5 },
			newId,
			{ defaultWidthTwips: 2880 },
		);
		expect(result?.grid).toEqual([1440, 720, 720]);
		expect(result?.rows[0]).toHaveLength(3);
	});

	it('splits every row of a vertical merge with a vertical line', () => {
		const table = plain(2, 1);
		table.rows[0]![0]!.verticalMerge = 'restart';
		table.rows[1]![0]!.verticalMerge = 'continue';
		const result = drawTableLine(
			table,
			{ orientation: 'vertical', row: 0, index: 0, fraction: 0.5 },
			newId,
		);
		expect(shape(result!).map((row) => row.map((c) => c.split(':')[1]))).toEqual([
			['1^', '1^'],
			['1|', '1|'],
		]);
	});

	it('splits a cell into two rows with a horizontal line', () => {
		const result = drawTableLine(
			plain(1, 2),
			{ orientation: 'horizontal', row: 0, index: 1, fraction: 0.5 },
			newId,
		);
		expect(result?.rows).toHaveLength(2);
		expect(shape(result!)[0]).toEqual(['r0c0:1^', 'r0c1:1']);
		expect(shape(result!)[1]?.[0]).toBe(':1|');
	});

	it('takes a vertical merge apart at the nearest row boundary', () => {
		const table = plain(3, 2);
		table.rows[0]![0]!.verticalMerge = 'restart';
		table.rows[1]![0]!.verticalMerge = 'continue';
		table.rows[2]![0]!.verticalMerge = 'continue';
		const result = drawTableLine(
			table,
			{ orientation: 'horizontal', row: 0, index: 0, fraction: 0.7 },
			newId,
		);
		expect(result?.rows.map((row) => row[0]?.verticalMerge)).toEqual([
			'restart',
			'continue',
			undefined,
		]);
	});
});

describe('drawTableLine across several cells', () => {
	it('splits every crossed row with one vertical line and widens the others', () => {
		const result = drawTableLine(
			plain(3, 2),
			{
				orientation: 'vertical',
				row: 0,
				index: 0,
				fraction: 0.5,
				through: [{ row: 1, index: 0 }],
			},
			newId,
		);
		expect(result?.grid).toEqual([720, 720, 1440]);
		expect(shape(result!)).toEqual([
			['r0c0:1', ':1', 'r0c1:1'],
			['r1c0:1', ':1', 'r1c1:1'],
			['r2c0:2', 'r2c1:1'],
		]);
	});

	it('leaves a crossed cell alone when the line runs along its edge', () => {
		const table = plain(2, 2);
		table.rows[0] = [cell('wide', { gridSpan: 2 })];
		const result = drawTableLine(
			table,
			{
				orientation: 'vertical',
				row: 0,
				index: 0,
				fraction: 0.5,
				through: [{ row: 1, index: 0 }],
			},
			newId,
		);
		expect(result?.grid).toEqual([1440, 1440]);
		expect(shape(result!)).toEqual([
			['wide:1', ':1'],
			['r1c0:1', 'r1c1:1'],
		]);
	});

	it('splits the crossed cells of a row and runs the others through the new row', () => {
		const result = drawTableLine(
			plain(1, 3),
			{
				orientation: 'horizontal',
				row: 0,
				index: 0,
				fraction: 0.5,
				through: [{ row: 0, index: 1 }],
			},
			newId,
		);
		expect(shape(result!)).toEqual([
			['r0c0:1', 'r0c1:1', 'r0c2:1^'],
			[':1', ':1', ':1|'],
		]);
	});

	it('cuts a vertical merge the line crosses in its middle row', () => {
		const table = plain(3, 2);
		table.rows[0]![0]!.verticalMerge = 'restart';
		table.rows[1]![0]!.verticalMerge = 'continue';
		table.rows[2]![0]!.verticalMerge = 'continue';
		const result = drawTableLine(
			table,
			{
				orientation: 'horizontal',
				row: 1,
				index: 1,
				fraction: 0.5,
				through: [{ row: 1, index: 0 }],
			},
			newId,
		);
		expect(result?.rows.map((row) => row.map((c) => c.verticalMerge))).toEqual([
			['restart', undefined],
			['continue', undefined],
			['restart', undefined],
			['continue', undefined],
		]);
	});

	it('keeps a row that starts after the cut column beside its empty columns', () => {
		const table = plain(2, 3);
		table.rows[1] = [cell('late', { gridSpan: 2 })];
		table.rowProperties = [{}, { gridBefore: 1 }];
		const result = drawTableLine(
			table,
			{ orientation: 'vertical', row: 0, index: 0, fraction: 0.5 },
			newId,
		);
		expect(result?.grid).toEqual([720, 720, 1440, 1440]);
		expect(result?.rowProperties?.[1]?.gridBefore).toBe(2);
	});
});

describe('eraseTableEdges', () => {
	it('merges every pair of cells beside an erased column line', () => {
		const outcome = eraseTableEdges(
			plain(3, 2),
			[
				{ row: 0, index: 0, side: 'right' },
				{ row: 0, index: 1, side: 'left' },
				{ row: 1, index: 0, side: 'right' },
			],
			newId,
		);
		if (outcome.kind !== 'merged') throw new Error(outcome.kind);
		expect(shape(outcome.table)).toEqual([['r0c0/r0c1:2'], ['r1c0/r1c1:2'], ['r2c0:1', 'r2c1:1']]);
	});

	it('merges the cells above and below an erased row line, one merge per column', () => {
		const outcome = eraseTableEdges(
			plain(2, 2),
			[
				{ row: 0, index: 0, side: 'bottom' },
				{ row: 0, index: 1, side: 'bottom' },
			],
			newId,
		);
		if (outcome.kind !== 'merged') throw new Error(outcome.kind);
		expect(outcome.table.rows.map((row) => row.map((c) => c.verticalMerge))).toEqual([
			['restart', 'restart'],
			['continue', 'continue'],
		]);
	});

	it('names the outer sides of a table with merged cells', () => {
		const table = plain(2, 2);
		table.rows[0]![0]!.verticalMerge = 'restart';
		table.rows[1]![0]!.verticalMerge = 'continue';
		expect(eraseTableEdges(table, [{ row: 0, index: 0, side: 'bottom' }], newId)).toEqual({
			kind: 'outer',
			edges: [{ row: 0, index: 0, side: 'bottom' }],
		});
	});
});

describe('eraseTableEdge', () => {
	it('merges the cells on either side of an inner vertical line', () => {
		const outcome = eraseTableEdge(plain(2, 2), { row: 0, index: 0, side: 'right' }, newId);
		expect(outcome.kind).toBe('merged');
		if (outcome.kind !== 'merged') return;
		expect(shape(outcome.table)).toEqual([['r0c0/r0c1:2'], ['r1c0:1', 'r1c1:1']]);
	});

	it('merges the cells above and below an inner horizontal line', () => {
		const outcome = eraseTableEdge(plain(2, 2), { row: 1, index: 1, side: 'top' }, newId);
		if (outcome.kind !== 'merged') throw new Error(outcome.kind);
		expect(outcome.table.rows[0]?.[1]?.verticalMerge).toBe('restart');
		expect(outcome.table.rows[1]?.[1]?.verticalMerge).toBe('continue');
	});

	it('reports an outer line', () => {
		expect(eraseTableEdge(plain(2, 2), { row: 0, index: 0, side: 'left' }, newId).kind).toBe(
			'outer',
		);
		expect(eraseTableEdge(plain(2, 2), { row: 1, index: 1, side: 'bottom' }, newId).kind).toBe(
			'outer',
		);
	});

	it('refuses when the two cells do not form a rectangle', () => {
		const table = plain(2, 2);
		table.rows[0]![0]!.verticalMerge = 'restart';
		table.rows[1]![0]!.verticalMerge = 'continue';
		expect(eraseTableEdge(table, { row: 0, index: 0, side: 'right' }, newId).kind).toBe('refused');
	});

	it('picks the neighbour under the pointer along a merged side', () => {
		const table = plain(2, 2);
		table.rows[0]![1]!.verticalMerge = 'restart';
		table.rows[1]![1]!.verticalMerge = 'continue';
		const outcome = eraseTableEdge(
			table,
			{ row: 0, index: 0, side: 'bottom', fraction: 0.5 },
			newId,
		);
		expect(outcome.kind).toBe('merged');
	});
});

describe('drawnTableBox', () => {
	it('clamps to the column width and refuses a tiny rectangle', () => {
		expect(drawnTableBox(20000, 600, 9360)).toEqual({ widthTwips: 9360, heightTwips: 600 });
		expect(drawnTableBox(100, 600)).toBeUndefined();
	});
});

describe('the most columns a table may have', () => {
	it('draws up to 63 columns and no more', () => {
		const line = { orientation: 'vertical', row: 0, index: 0, fraction: 0.5 } as const;
		expect(drawTableLine(plain(1, 62), line, newId)?.grid).toHaveLength(63);
		expect(drawTableLine(plain(1, 63), line, newId)).toBeUndefined();
	});
});

it('erases on a copy: the table it was given stays as it was', () => {
	const table = plain(3, 2);
	const before = structuredClone(table);
	const edges = [0, 1, 2].map((row) => ({ row, index: 0, side: 'right' as const }));
	const outcome = eraseTableEdges(table, edges, newId);
	if (outcome.kind !== 'merged') throw new Error(outcome.kind);
	expect(shape(outcome.table).map((row) => row.length)).toEqual([1, 1, 1]);
	expect(table).toEqual(before);
});
