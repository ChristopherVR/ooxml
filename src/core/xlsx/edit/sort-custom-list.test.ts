// A sort by a custom list looks each value's list position up once per sorted line, from one first-occurrence map per level
// (`sort-keys.ts` `listLookup`), instead of scanning the list for both values of every comparison.
// These tests hold the lookup to the scan it replaces:
//  - fixed cases for duplicate list items (the first wins), whitespace (the value is trimmed, the
//    list item is not), blanks (last in both directions), values not in the list (after the listed
//    ones, numbers included), case sensitivity, descending order and two levels with lists;
//  - seeded random sorts equal a sort by a verbatim copy of the comparator it replaces;
//  - 20,000 rows by a 1024-item list of 250-character items sort well inside 2 s, and so do
//    20,000 unlisted texts that share their first 246 characters.
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { getCell, putCell } from '../cells';
import { compareText } from '../formula/text-compare';
import type { CellValue, Workbook, Worksheet } from '../model';
import { isCellError } from '../model';
import { createWorkbook } from '../workbook';
import { type SortKey, sortRows } from './sort';

const R = (ref: string) => parseRange(ref)!;
const sheetOf = (wb: Workbook): Worksheet => wb.sheets[0]!;
const column = (wb: Workbook, c: number, n: number): CellValue[] =>
	Array.from({ length: n }, (_v, i) => getCell(sheetOf(wb), i, c)?.value ?? null);

/** A workbook whose first sheet holds `rows` from A1, a `null` leaving the cell out. */
function sheetWith(rows: CellValue[][]): Workbook {
	const wb = createWorkbook();
	rows.forEach((values, r) =>
		values.forEach((value, c) => {
			if (value !== null) putCell(sheetOf(wb), r, c, { value });
		}),
	);
	return wb;
}

/** Sorts column A (rows 1 to `values.length`, no header) by `key` and returns it. */
function sortColumn(
	values: CellValue[],
	key: Omit<SortKey, 'col'>,
	caseSensitive = false,
): CellValue[] {
	const wb = sheetWith(values.map((v) => [v]));
	sortRows(sheetOf(wb), R(`A1:A${values.length}`), [{ col: 0, ...key }], false, { caseSensitive });
	return column(wb, 0, values.length);
}

describe('custom-list sort: list positions', () => {
	it('ranks a duplicated list item at its first occurrence', () => {
		expect(sortColumn(['a', 'b'], { customList: ['b', 'a', 'b'] })).toEqual(['b', 'a']);
		expect(sortColumn(['c', 'a', 'b'], { customList: ['a', 'c', 'b', 'a'] })).toEqual([
			'a',
			'c',
			'b',
		]);
		// By case: 'X' and 'x' are one item unless the sort is case sensitive.
		expect(sortColumn(['y', 'x'], { customList: ['X', 'y', 'x'] })).toEqual(['x', 'y']);
		expect(sortColumn(['x', 'y'], { customList: ['X', 'y', 'x'] }, true)).toEqual(['y', 'x']);
	});

	it('trims the value but not the list item', () => {
		expect(sortColumn(['Tue', '  Mon  ', 'Sun'], { customList: ['Sun', 'Mon', 'Tue'] })).toEqual([
			'Sun',
			'  Mon  ',
			'Tue',
		]);
		// ' Tue' in the list matches no trimmed value, so 'Tue' is unlisted and follows 'Mon'.
		expect(sortColumn(['Tue', 'Mon'], { customList: [' Tue', 'Mon'] })).toEqual(['Mon', 'Tue']);
		// A list item '' matches a value of spaces only (not blank: a blank cell is null or '').
		expect(sortColumn(['b', '   '], { customList: ['', 'b'] })).toEqual(['   ', 'b']);
		expect(sortColumn(['   ', 'b'], { customList: ['b'] })).toEqual(['b', '   ']);
	});

	it('keeps blank cells last in both directions', () => {
		const values: CellValue[] = ['b', null, 'zz', 'a', '', 'b'];
		const list = ['b', 'a'];
		const up = sortColumn(values, { customList: list });
		expect(up.slice(0, 4)).toEqual(['b', 'b', 'a', 'zz']);
		expect(up.slice(4).every((v) => v === null || v === '')).toBe(true);
		const down = sortColumn(values, { customList: list, descending: true });
		expect(down.slice(0, 4)).toEqual(['a', 'b', 'b', 'zz']);
		expect(down.slice(4).every((v) => v === null || v === '')).toBe(true);
	});

	it('puts values not in the list after the listed ones, in their own order', () => {
		const values: CellValue[] = [3, 'a', 'y', 1, 'z', true, { error: '#N/A' }, '2', 2];
		const list = ['z', 'y', '2'];
		expect(sortColumn(values, { customList: list })).toEqual([
			'z',
			'y',
			'2',
			1,
			2,
			3,
			'a',
			true,
			{ error: '#N/A' },
		]);
		// Descending reverses the list order and the unlisted order; listed still come first.
		expect(sortColumn(values, { customList: list, descending: true })).toEqual([
			'2',
			'y',
			'z',
			{ error: '#N/A' },
			true,
			'a',
			3,
			2,
			1,
		]);
	});

	it('matches list items case-insensitively unless the sort is case sensitive', () => {
		expect(sortColumn(['a', 'B'], { customList: ['b', 'A'] })).toEqual(['B', 'a']);
		// Case sensitive: neither 'a' nor 'B' is in the list, so they sort as text.
		expect(sortColumn(['B', 'a'], { customList: ['b', 'A'] }, true)).toEqual(['a', 'B']);
		expect(sortColumn(['APPLE', 'pear', 'Apple'], { customList: ['pear', 'apple'] })).toEqual([
			'pear',
			'APPLE',
			'Apple',
		]);
		expect(
			sortColumn(['APPLE', 'pear', 'Apple', 'apple'], { customList: ['pear', 'apple'] }, true),
		).toEqual(['pear', 'apple', 'Apple', 'APPLE']);
	});

	it('orders descending by the reversed list', () => {
		expect(
			sortColumn(['Low', 'High', 'Medium', 'High'], {
				customList: ['High', 'Medium', 'Low'],
				descending: true,
			}),
		).toEqual(['Low', 'Medium', 'High', 'High']);
	});

	it('gives each level its own list', () => {
		const wb = sheetWith([
			['lo', 'a', 1],
			['hi', 'b', 2],
			['lo', 'c', 3],
			['hi', 'a', 4],
			['mid', 'b', 5],
			['lo', 'b', 6],
		]);
		sortRows(
			sheetOf(wb),
			R('A1:C6'),
			[
				{ col: 0, customList: ['hi', 'mid', 'lo'] },
				{ col: 1, customList: ['c', 'b', 'a'], descending: true },
			],
			false,
		);
		expect(column(wb, 2, 6)).toEqual([4, 2, 5, 1, 6, 3]);
	});

	it('sorts columns left to right by a list', () => {
		const wb = sheetWith([
			['Wed', 'Mon', 'Tue'],
			[3, 1, 2],
		]);
		sortRows(sheetOf(wb), R('A1:C2'), [{ col: 0, customList: ['Mon', 'Tue', 'Wed'] }], false, {
			leftToRight: true,
		});
		expect([0, 1, 2].map((c) => getCell(sheetOf(wb), 1, c)?.value)).toEqual([1, 2, 3]);
	});
});

// The comparator before the list lookup was added (`sort-keys.ts` `compareCellValues` and
// `listIndex`, verbatim but for the names), the reference for the seeded comparison.
function refRank(value: CellValue): number {
	if (typeof value === 'number') return 0;
	if (typeof value === 'string') return 1;
	if (typeof value === 'boolean') return 2;
	if (isCellError(value)) return 3;
	return 4;
}
const refBlank = (value: CellValue): boolean => value === null || value === '';
function refListIndex(list: readonly string[], value: CellValue, caseSensitive: boolean): number {
	if (typeof value !== 'string') return -1;
	const text = value.trim();
	return list.findIndex((item) =>
		caseSensitive ? item === text : item.toLowerCase() === text.toLowerCase(),
	);
}
function refCompare(
	a: CellValue,
	b: CellValue,
	descending: boolean,
	caseSensitive: boolean,
	list: readonly string[] | undefined,
): number {
	const blankA = refBlank(a);
	const blankB = refBlank(b);
	if (blankA || blankB) return blankA === blankB ? 0 : blankA ? 1 : -1;
	let result: number;
	const ia = list ? refListIndex(list, a, caseSensitive) : -1;
	const ib = list ? refListIndex(list, b, caseSensitive) : -1;
	if (ia >= 0 || ib >= 0) {
		if (ia < 0 || ib < 0) return ia >= 0 ? -1 : 1;
		result = ia - ib;
	} else {
		const ra = refRank(a);
		const rb = refRank(b);
		if (ra !== rb) result = ra - rb;
		else if (typeof a === 'number' && typeof b === 'number') result = a - b;
		else if (typeof a === 'string' && typeof b === 'string')
			result = compareText(a, b, caseSensitive);
		else if (typeof a === 'boolean' && typeof b === 'boolean') result = Number(a) - Number(b);
		else result = 0;
	}
	return descending ? -result : result;
}

/** Mulberry32: a small seeded generator, so a failure replays. */
function random(seed: number): () => number {
	let s = seed >>> 0;
	return () => {
		s = (s + 0x6d2b79f5) >>> 0;
		let t = s;
		t = Math.imul(t ^ (t >>> 15), t | 1);
		t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
		return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
	};
}

const WORDS = ['a', 'A', 'b', 'B', 'ab', 'Ab', 'é', 'E', 'e', '', ' ', 'x y', 'Mon', 'mon', 'MON'];

describe('custom-list sort: the lookup equals the scan it replaces', () => {
	it('gives the order of the previous comparator on seeded random sheets', () => {
		const next = random(20251201);
		const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
		const pad = (word: string): string => {
			const roll = next();
			return roll < 0.15 ? ` ${word}` : roll < 0.3 ? `${word}  ` : word;
		};
		const value = (): CellValue => {
			const roll = next();
			if (roll < 0.08) return null;
			if (roll < 0.16) return Math.floor(next() * 4);
			if (roll < 0.2) return next() < 0.5;
			if (roll < 0.23) return { error: '#N/A' };
			return pad(pick(WORDS));
		};
		for (let round = 0; round < 300; round++) {
			const rows = 1 + Math.floor(next() * 40);
			const levels = 1 + Math.floor(next() * 2);
			const caseSensitive = next() < 0.5;
			const keys: SortKey[] = Array.from({ length: levels }, (_v, col) => {
				const key: SortKey = { col };
				if (next() < 0.5) key.descending = true;
				if (next() < 0.85)
					key.customList = Array.from({ length: Math.floor(next() * 8) }, () =>
						next() < 0.2 ? pad(pick(WORDS)) : pick(WORDS),
					);
				return key;
			});
			// The last column numbers the rows, so the result shows the order, ties included.
			const data = Array.from({ length: rows }, (_v, r) => [
				...Array.from({ length: levels }, value),
				r + 1,
			]);
			const expected = [...data]
				.sort((a, b) => {
					for (const key of keys) {
						const result = refCompare(
							a[key.col]!,
							b[key.col]!,
							!!key.descending,
							caseSensitive,
							key.customList,
						);
						if (result) return result;
					}
					return 0;
				})
				.map((r) => r[levels]);
			const wb = sheetWith(data);
			sortRows(
				sheetOf(wb),
				{ start: { row: 0, col: 0 }, end: { row: rows - 1, col: levels } },
				keys,
				false,
				{
					caseSensitive,
				},
			);
			expect(column(wb, levels, rows), `round ${round}`).toEqual(expected);
		}
	});
});

describe('custom-list sort: cost', () => {
	it('sorts 20,000 rows by a 1024-item list of 250-character items well inside 2 s', () => {
		// Items differ only at their end, so every comparison of the old scan read whole items.
		// No leading space: a sort trims the value and not the item, so `slice(-250)` of a
		// space-separated run left every value unlisted and timed the text order instead.
		const items = Array.from(
			{ length: 1024 },
			(_v, i) => `${'Item '.repeat(50).slice(0, 246)}${String(i).padStart(4, '0')}`,
		);
		expect(items.every((item) => item.length === 250 && item === item.trim())).toBe(true);
		const next = random(20000);
		const rows = 20000;
		const wb = createWorkbook();
		for (let r = 0; r < rows; r++) {
			// About 7% of the values are not in the list.
			const i = Math.floor(next() * 1100);
			putCell(sheetOf(wb), r, 0, { value: i < 1024 ? items[1023 - i]! : `unlisted ${i}` });
		}
		const started = performance.now();
		sortRows(sheetOf(wb), R(`A1:A${rows}`), [{ col: 0, customList: items }], false);
		const elapsed = performance.now() - started;
		const sorted = column(wb, 0, rows) as string[];
		const position = new Map(items.map((item, i) => [item, i]));
		const ranks = sorted.map((v) => position.get(v) ?? Infinity);
		expect(ranks.every((rank, i) => i === 0 || ranks[i - 1]! <= rank)).toBe(true);
		expect(ranks.filter((rank) => rank === Infinity).length).toBeGreaterThan(1000);
		expect(ranks.filter((rank) => rank !== Infinity).length).toBeGreaterThan(18000);
		expect(elapsed).toBeLessThan(2000);
	});

	it('sorts 20,000 unlisted 250-character texts that share their beginning well inside 2 s', () => {
		// Each comparison used to walk both texts to their last characters (`compareText`).
		const texts = Array.from(
			{ length: 1024 },
			(_v, i) => `${'Item '.repeat(50).slice(0, 246)}${String(i).padStart(4, '0')}`,
		);
		const next = random(7);
		const rows = 20000;
		const wb = createWorkbook();
		for (let r = 0; r < rows; r++)
			putCell(sheetOf(wb), r, 0, { value: texts[Math.floor(next() * 1024)]! });
		const started = performance.now();
		sortRows(sheetOf(wb), R(`A1:A${rows}`), [{ col: 0 }], false);
		const elapsed = performance.now() - started;
		const sorted = column(wb, 0, rows) as string[];
		expect(sorted.every((v, i) => i === 0 || compareText(sorted[i - 1]!, v) <= 0)).toBe(true);
		expect(elapsed).toBeLessThan(2000);
	});
});
