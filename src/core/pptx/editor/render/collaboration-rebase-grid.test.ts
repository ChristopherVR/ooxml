/** Rows and columns come, go and are merged while somebody else types: values keep their place. */
import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../index';
import { rebaseSlides } from './collaboration-rebase';
import { REMOTE_EDIT_DROPPED, sharedSlideRecord } from './collaboration-remote-values';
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
		expect(merge(rows, moved, edited)).toStrictEqual(['a 1', 'b -', 'c X', 'd 4']);
		expect(merge(rows, edited, moved)).toStrictEqual(['c 3', 'a 1', 'b -', 'd 4']);
	});

	const plans = [
		['Plan', 'Mail', 'Audit'],
		['Basic', 'Yes', 'Yes'],
		['Pro', 'Yes', 'Yes'],
	];
	const team = ['Team', 'Yes', 'Yes'];
	const withoutAudit = [plans[0]!, plans[1]!, ['Pro', 'Yes', 'No']];
	const flipped = (cells: Cells): Cells => cells[0]!.map((_, at) => cells.map((row) => row[at]!));

	it('does not take a new row for one that says almost the same', () => {
		const changed = [plans[0]!, plans[2]!, team];
		const expected = ['Plan Mail Audit', 'Pro Yes No', 'Team Yes Yes'];
		expect(merge(plans, changed, withoutAudit)).toStrictEqual(expected);
		expect(merge(plans, withoutAudit, changed)).toStrictEqual(expected);
		const columns = mergedRows(flipped(plans), flipped(changed), flipped(withoutAudit));
		expect(columns.map((row) => row.map((cell) => cell.text))).toStrictEqual([
			['Plan', 'Pro', 'Team'],
			['Mail', 'Yes', 'Yes'],
			['Audit', 'No', 'Yes'],
		]);
	});

	it('keeps the room and says so when an edited row could be another one now', () => {
		const changed = [plans[0]!, team, plans[2]!];
		const edited = [plans[0]!, ['Basic', 'Yes', 'No'], plans[2]!];
		const [slide] = rebaseSlides(table(plans), table(edited), table(changed));
		expect(slide).toMatchObject(table(changed)[0]!);
		expect(slide!.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, elementId: 't' }]);
		// It is about this person's screen, so it is not shared.
		expect(sharedSlideRecord(slide!).warnings).toBeUndefined();
	});

	it('keeps blank rows in place while they are filled in', () => {
		const base = [
			['H', 'K'],
			['', ''],
			['', ''],
			['', ''],
		];
		const filled = [
			['H', 'K'],
			['one', ''],
			['', ''],
			['three', ''],
		];
		const typed = [
			['H', 'K'],
			['', 'typed'],
			['', ''],
			['', ''],
		];
		const expected = ['H K', 'one typed', '- -', 'three -'];
		expect(merge(base, filled, typed)).toStrictEqual(expected);
		expect(merge(base, typed, filled)).toStrictEqual(expected);
	});

	it('keeps one version when a blank row was filled in or a full one put in beside it', () => {
		const base = [
			['H', 'K'],
			['', ''],
			['', ''],
		];
		const more = [
			['H', 'K'],
			['one', ''],
			['', ''],
			['', ''],
		];
		const typed = [
			['H', 'K'],
			['', 'typed'],
			['', ''],
		];
		expect(mergedRows(base, typed, more)).toStrictEqual(mergedRows(more, more, more));
		expect(mergedRows(base, more, typed)).toStrictEqual(mergedRows(typed, typed, typed));
	});

	it('keeps what is typed in a blank row in place when a blank row is added at the end', () => {
		const base = [
			['H', 'K'],
			['', ''],
			['', ''],
		];
		const more = [...base, ['', '']];
		const typed = [
			['H', 'K'],
			['', 'typed'],
			['', ''],
		];
		const expected = ['H K', '- typed', '- -', '- -'];
		expect(merge(base, more, typed)).toStrictEqual(expected);
		expect(merge(base, typed, more)).toStrictEqual(expected);
	});

	it('says so when the row somebody typed in was moved and changed', () => {
		const moved = [['c', '9'], rows[0]!, rows[1]!, rows[3]!];
		const edited = [rows[0]!, rows[1]!, ['c', 'X'], rows[3]!];
		const [slide] = rebaseSlides(table(rows), table(edited), table(moved));
		expect(slide).toMatchObject(table(moved)[0]!);
		expect(slide!.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, elementId: 't' }]);
	});

	it('merges a table too large to compare only where rows stayed in place', () => {
		const large = Array.from({ length: 3000 }, (_, row) => [`r${row}`, 'v']);
		const replace = (at: number, row: string[]) =>
			large.map((old, index) => (index === at ? row : old));
		const elsewhere = replace(0, ['new', 'v']).with(2999, ['last', 'v']);
		const typed = replace(5, ['r5', 'typed']);
		expect(mergedRows(large, typed, elsewhere)[5]![1]!.text).toBe('typed');
		// Every row moved up by one: row 5 is another one now.
		const shifted = [...large.slice(1, -1), ['x', 'v'], ['y', 'v']];
		expect(mergedRows(large, typed, shifted)).toStrictEqual(mergedRows(shifted, shifted, shifted));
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
			expect(merge(base, changed, edited)).toStrictEqual(merge([heads], edited, edited));
			expect(merge(base, edited, changed)).toStrictEqual(merge([heads], changed, changed));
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
		[
			'typing in the first of the merged cells',
			across,
			[base[0]!, ['typed', '2B', '2C'], base[2]!],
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
			const [whole] = rebaseSlides([], table(room), table(room));
			const kept = (whole!.elements[0] as unknown as { tableData: { rows: { cells: Cell[] }[] } })
				.tableData.rows;
			expect(JSON.stringify(result) === JSON.stringify(kept.map((row) => row.cells))).toBe(!both);
		}
	});

	it('keeps a merge when the other typed the very text it left in the first cell', () => {
		const typedAlike: Cells = [base[0]!, ['2A 2B', '2B', '2C'], base[2]!];
		for (const [local, room] of [
			[across, typedAlike],
			[typedAlike, across],
		] as const) {
			expect(mergedRows(base, local, room)[1]![0]).toMatchObject({ text: '2A 2B', gridSpan: 2 });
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
		// With 3 every row and column says the same but for its name.
		const filled = below(4);
		const text = (row: string, column: string): string =>
			row === '' || column === ''
				? row + column
				: filled === 3
					? 'Yes'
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
			const isWhole = JSON.stringify(result) === JSON.stringify(room);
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

it('never moves what is typed while blank rows are filled in', { timeout: 60_000 }, () => {
	let state = 9;
	const below = (count: number): number => {
		state = (state * 1103515245 + 12345) & 0x7fffffff;
		return (state >> 8) % count;
	};
	const wrong: unknown[] = [];
	for (let round = 0; round < 20_000; round++) {
		const base = [['H', 'K'], ...Array.from({ length: 2 + below(5) }, () => ['', ''])];
		const filled = base.map((row, at) => (at > 0 && below(2) === 0 ? [`a${below(3)}`, ''] : row));
		const at = 1 + below(base.length - 1);
		const typed = base.map((row, index) => (index === at ? ['', 'typed'] : row));
		const expected = filled.map((row, index) => (index === at ? [row[0]!, 'typed'] : row));
		for (const [local, room] of [
			[filled, typed],
			[typed, filled],
		] as const) {
			const result = mergedRows(base, local, room).map((row) => row.map((cell) => cell.text));
			if (JSON.stringify(result) !== JSON.stringify(expected)) {
				wrong.push({ base, local, room, result });
			}
		}
	}
	expect(wrong.slice(0, 3)).toStrictEqual([]);
});
