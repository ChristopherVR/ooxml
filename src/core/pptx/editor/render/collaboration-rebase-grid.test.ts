/** Rows and columns come, go and are merged while somebody else types: values keep their place. */
import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../index';
import { rebaseSlides } from './collaboration-rebase';
import { spansFit } from './collaboration-table-spans';

interface Cell {
	text: string;
	gridSpan?: number;
	rowSpan?: number;
	hMerge?: boolean;
	vMerge?: boolean;
}
type Cells = (string | Cell)[][];

const deck = (key: string, data: unknown): PptxSlide[] =>
	[{ id: 'p', elements: [{ id: 't', type: 'table', [key]: data }] }] as unknown as PptxSlide[];
const table = (rows: Cells) =>
	deck('tableData', {
		columnWidths: rows[0]!.map(() => 1 / rows[0]!.length),
		rows: rows.map((row) => ({
			height: 20,
			cells: row.map((cell) => (typeof cell === 'string' ? { text: cell } : cell)),
		})),
	});
const mergedRows = (base: Cells, local: Cells, room: Cells): Cell[][] => {
	const [slide] = rebaseSlides(table(base), table(local), table(room));
	const { tableData } = slide!.elements[0] as unknown as {
		tableData: { columnWidths: number[]; rows: { cells: Cell[] }[] };
	};
	for (const row of tableData.rows) {
		expect(row.cells).toHaveLength(tableData.columnWidths.length);
	}
	return tableData.rows.map((row) => row.cells);
};
const merge = (base: Cells, local: Cells, room: Cells): string[] =>
	mergedRows(base, local, room).map((row) => row.map((cell) => cell.text || '-').join(' '));

const rows = [
	['a', '1'],
	['b', ''],
	['c', '3'],
	['d', '4'],
];
const typedIn = [rows[0]!, ['b', 'X'], rows[2]!, rows[3]!];

describe('rows that come and go', () => {
	it.each<[string, Cells, string[]]>([
		[
			'two put in apart',
			[rows[0]!, ['n', ''], rows[1]!, rows[2]!, ['m', ''], rows[3]!],
			['a 1', 'n -', 'b X', 'c 3', 'm -', 'd 4'],
		],
		['two taken out apart', [rows[1]!, rows[3]!], ['b X', 'd 4']],
		['one out, one in at the end', [...rows.slice(1), ['z', '']], ['b X', 'c 3', 'd 4', 'z -']],
		['one in, one out at the end', [['z', ''], ...rows.slice(0, 3)], ['z -', 'a 1', 'b X', 'c 3']],
	])('keeps what somebody typed in its row: %s', (_name, changed, expected) => {
		expect(merge(rows, changed, typedIn)).toStrictEqual(expected);
		expect(merge(rows, typedIn, changed)).toStrictEqual(expected);
	});

	it('keeps what somebody typed in a row beside one that moved', () => {
		const changed = [rows[1]!, rows[0]!, rows[3]!, rows[2]!];
		const edited = [rows[0]!, rows[1]!, ['c', 'X'], rows[3]!];
		for (const result of [merge(rows, changed, edited), merge(rows, edited, changed)]) {
			expect(result.filter((row) => row.includes('X'))).toStrictEqual(['c X']);
		}
	});

	it('keeps one version when the very row somebody typed in moved', () => {
		const moved = [rows[2]!, rows[0]!, rows[1]!, rows[3]!];
		const edited = [rows[0]!, rows[1]!, ['c', 'X'], rows[3]!];
		expect(merge(rows, moved, edited)).toStrictEqual(['c 3', 'a 1', 'b -', 'd 4']);
		expect(merge(rows, edited, moved)).toStrictEqual(['a 1', 'b -', 'c X', 'd 4']);
	});
});

describe('columns that come and go', () => {
	const heads = ['A', 'B', 'C'];
	const blank = ['', '', ''];
	const edited = [heads, ['', '', 'x'], blank, blank];

	it.each<[string, Cells, string[]]>([
		[
			'one out, one in at the end',
			[['A', 'C', 'N'], blank, blank, blank],
			['A C N', '- x -', '- - -', '- - -'],
		],
		[
			'one in at the start, one out',
			[['N', 'A', 'C'], blank, blank, blank],
			['N A C', '- - x', '- - -', '- - -'],
		],
		[
			'a heading renamed',
			[['A', 'B', 'Cost'], blank, blank, blank],
			['A B Cost', '- - x', '- - -', '- - -'],
		],
	])('keeps a value under its heading: %s', (_name, changed, expected) => {
		const base = [heads, blank, blank, blank];
		expect(merge(base, changed, edited)).toStrictEqual(expected);
		expect(merge(base, edited, changed)).toStrictEqual(expected);
	});

	it('keeps one version when the heading somebody typed under is another one', () => {
		const base = [heads, blank, blank, blank];
		for (const other of ['N', 'Total', '']) {
			const changed = [['A', 'B', other], blank, blank, blank];
			expect(merge(base, changed, edited)[1]).toBe('- - -');
			expect(merge(base, edited, changed)[0]).toBe('A B C');
		}
	});

	it('keeps a chart value with its category when as many went as came', () => {
		const chart = (categories: string[], values: number[]) =>
			deck('chartData', { categories, series: [{ name: 'S', values }] });
		const base = chart(['a', 'b', 'c'], [0, 0, 0]);
		const changed = chart(['a', 'c', 'n'], [0, 0, 0]);
		const typed = chart(['a', 'b', 'c'], [0, 0, 7]);
		for (const [local, room] of [
			[changed, typed],
			[typed, changed],
		] as const) {
			expect(rebaseSlides(base, local, room)[0]!.elements[0]).toMatchObject({
				chartData: { categories: ['a', 'c', 'n'], series: [{ values: [0, 7, 0] }] },
			});
		}
	});
});

it('merges a series whose values were all replaced, by its name', () => {
	const chart = (values: number[], color?: string) =>
		deck('chartData', { categories: ['a', 'b'], series: [{ name: 'S', values, color }] });
	const [slide] = rebaseSlides(chart([1, 2]), chart([5, 6]), chart([1, 2], '#ff0000'));
	expect(slide!.elements[0]).toMatchObject({
		chartData: { series: [{ name: 'S', values: [5, 6], color: '#ff0000' }] },
	});
});

describe('merged cells', () => {
	const base = [
		['1A', '1B', '1C'],
		['2A', '2B', '2C'],
		['3A', '3B', '3C'],
	];
	const across: Cells = [
		base[0]!,
		[{ text: '2A 2B', gridSpan: 2 }, { text: '', hMerge: true }, '2C'],
		base[2]!,
	];
	const down: Cells = [
		base[0]!,
		[{ text: '2A 3A', rowSpan: 2 }, '2B', '2C'],
		[{ text: '', vMerge: true }, '3B', '3C'],
	];
	const withColumn = (at: number): Cells =>
		base.map((row) => [...row.slice(0, at), 'N', ...row.slice(at)]);
	const withRow = (at: number): Cells => [...base.slice(0, at), ['n', 'n', 'n'], ...base.slice(at)];
	const less = (at: number): Cells => base.map((row) => row.filter((_, index) => index !== at));

	it.each<[string, Cells, Cells, boolean]>([
		['a column put into the merged cells', across, withColumn(1), false],
		['a column put in beside them', across, withColumn(2), true],
		['their second column taken out', across, less(1), false],
		['their first column taken out', across, less(0), false],
		['a row put into the merged cells', down, withRow(2), false],
		['a row put in above them', down, withRow(1), true],
		['their second row taken out', down, base.slice(0, 2), false],
		['their first row taken out', down, [base[0]!, base[2]!], false],
		[
			'cells merged that overlap',
			across,
			[base[0]!, ['2A', { text: '2B 2C', gridSpan: 2 }, { text: '', hMerge: true }], base[2]!],
			false,
		],
		[
			'typing in a cell that was merged away',
			across,
			[base[0]!, ['2A', 'typed', '2C'], base[2]!],
			false,
		],
		['typing in another cell', across, [base[0]!, base[1]!, ['3A', 'typed', '3C']], true],
	])('fit after a merge, or one version stays whole: %s', (_name, merged, other, both) => {
		for (const [local, room] of [
			[merged, other],
			[other, merged],
		] as const) {
			const result = mergedRows(base, local, room);
			expect(spansFit(result.map((cells) => ({ cells })))).toBeTruthy();
			const [whole] = rebaseSlides([], table(local), table(local));
			const kept = (whole!.elements[0] as unknown as { tableData: { rows: { cells: Cell[] }[] } })
				.tableData.rows;
			expect(JSON.stringify(result) === JSON.stringify(kept.map((row) => row.cells))).toBe(!both);
		}
	});
});

it('never puts a value under another heading or in another row', { timeout: 60_000 }, () => {
	let state = 5;
	const below = (count: number): number => {
		state = (state * 1103515245 + 12345) & 0x7fffffff;
		return (state >> 8) % count;
	};
	/** Takes some out and puts new ones in, one to three times. */
	const change = (names: readonly string[], fresh: string): string[] => {
		const next = [...names];
		for (let times = 1 + below(3); times > 0; times--) {
			if (below(2) === 0 && next.length > 2) {
				next.splice(1 + below(next.length - 1), 1);
			} else {
				next.splice(1 + below(next.length), 0, `${fresh}${times}`);
			}
		}
		return next;
	};
	const wrong: unknown[] = [];
	let whole = 0;
	for (let round = 0; round < 20_000; round++) {
		const heads = ['', ...'ABCDE'.slice(0, 2 + below(4))];
		const names = ['', ...'pqrst'.slice(0, 2 + below(4))];
		const filled = below(3);
		const text = (row: string, column: string): string =>
			row === '' || column === ''
				? row + column
				: filled === 0 || row.length + column.length > 2
					? ''
					: filled === 1
						? '0'
						: row + column;
		const cells = (rowNames: string[], columnNames: string[]): string[][] =>
			rowNames.map((row) => columnNames.map((column) => text(row, column)));
		const base = cells(names, heads);
		const byRow = below(2) === 0;
		const changed = byRow ? cells(change(names, 'n'), heads) : cells(names, change(heads, 'N'));
		const typed = base.map((row) => [...row]);
		const [y, x] = [1 + below(names.length - 1), 1 + below(heads.length - 1)];
		typed[y]![x] = 'typed';
		for (const [local, room] of [
			[changed, typed],
			[typed, changed],
		] as const) {
			const result = mergedRows(base, local, room).map((row) => row.map((cell) => cell.text));
			const stays = changed[0]!.includes(heads[x]!) && changed.some((row) => row[0] === names[y]);
			const isWhole = JSON.stringify(result) === JSON.stringify(local);
			const row = result.find((item) => item.includes('typed'));
			if (row && (row[0] !== names[y] || result[0]![row.indexOf('typed')] !== heads[x])) {
				wrong.push({ base, local, room, result });
			} else if (stays && isWhole) {
				whole++;
			} else if (stays && !row) {
				wrong.push({ base, local, room, result });
			}
		}
	}
	expect(wrong.slice(0, 3)).toStrictEqual([]);
	expect(wrong).toHaveLength(0);
	expect(whole).toBeLessThan(400);
});
