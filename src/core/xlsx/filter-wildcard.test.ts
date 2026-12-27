// A custom filter's `equal` / `notEqual` operand with wildcards was matched by a generated regular
// expression, whose repeated `*` groups backtrack exponentially on a long cell text. The loader
// runs the criteria on the hidden rows of a filter range, so the file chose how long a load took.
import { describe, expect, it } from 'vitest';
import { parseRange } from './address';
import { getCell, putCell } from './cells';
import { compileAutoFilter } from './filter-criteria';
import type { AutoFilterColumn, CustomFilterCondition } from './model';
import { loadXlsx } from './read';
import { createWorkbook } from './workbook';
import { saveXlsx } from './write';

/** The regular expression the criteria used before, kept as the reference for what matches. */
function reference(pattern: string): RegExp | undefined {
	let out = '';
	let wild = false;
	for (let i = 0; i < pattern.length; i++) {
		const ch = pattern[i]!;
		if (ch === '~' && i + 1 < pattern.length) {
			wild = true;
			out += pattern[++i]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
		} else if (ch === '*') {
			out += '[\\s\\S]*';
			wild = true;
		} else if (ch === '?') {
			out += '[\\s\\S]';
			wild = true;
		} else out += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	}
	return wild ? new RegExp(`^${out}$`, 'i') : undefined;
}

const condition = (value: string, operator: CustomFilterCondition['operator'] = 'equal') => ({
	custom: { conditions: [{ operator, value }] },
});

function visible(texts: string[], column: Omit<AutoFilterColumn, 'offset'>): string[] {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, { value: 'H' });
	texts.forEach((value, i) => putCell(sheet, i + 1, 0, { value }));
	const filter = {
		range: parseRange(`A1:A${texts.length + 1}`)!,
		columns: [{ offset: 0, ...column }],
	};
	const test = compileAutoFilter(workbook, sheet, filter, {});
	return texts.filter((_, i) => test(i + 1));
}

// Small seeded generator (mulberry32) so a failure reproduces.
function rng(seed: number): () => number {
	let a = seed;
	return () => {
		a = (a + 0x6d2b79f5) | 0;
		let t = Math.imul(a ^ (a >>> 15), 1 | a);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
	};
}

const SLOW = `${'*a'.repeat(12)}*b`;
const LONG = 'a'.repeat(30);

describe('custom filter wildcards', () => {
	it('match the same texts as the regular expression they replace', () => {
		const rand = rng(45);
		const pick = (chars: string, n: number) =>
			Array.from({ length: n }, () => chars[Math.floor(rand() * chars.length)]).join('');
		for (let i = 0; i < 300; i++) {
			const pattern = pick('ab*?~A.', 1 + Math.floor(rand() * 6));
			const texts = Array.from({ length: 6 }, () => pick('abAB.*?~', Math.floor(rand() * 7)));
			const regex = reference(pattern);
			if (!regex) continue;
			// `*` also shows an empty text, as in Excel ("any" in `excel-view-behaviour.json`, row 16).
			const expected = texts.filter((text) => regex.test(text));
			expect(visible(texts, condition(pattern)), `${pattern} ${JSON.stringify(texts)}`).toEqual(
				expected,
			);
		}
	});

	it('match a pattern of many stars against a long text in linear time', () => {
		const started = performance.now();
		expect(visible([LONG, LONG, `${LONG}b`], condition(SLOW))).toEqual([`${LONG}b`]);
		expect(visible([LONG, `${LONG}b`], condition(SLOW, 'notEqual'))).toEqual([LONG]);
		expect(performance.now() - started).toBeLessThan(500);
	});

	it('load a file whose hidden filter rows meet such a pattern without stalling', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		putCell(sheet, 0, 0, { value: 'H' });
		for (let row = 1; row <= 5; row++) {
			putCell(sheet, row, 0, { value: LONG });
			sheet.rowInfo.set(row, { hidden: true });
		}
		sheet.autoFilter = {
			range: parseRange('A1:A6')!,
			columns: [{ offset: 0, ...condition(SLOW) }],
		};
		const bytes = await saveXlsx(workbook);
		const started = performance.now();
		const loaded = await loadXlsx(bytes);
		expect(performance.now() - started).toBeLessThan(2000);
		expect(getCell(loaded.sheets[0]!, 1, 0)?.value).toBe(LONG);
		expect(loaded.sheets[0]!.rowInfo.get(1)?.filteredOut).toBe(true);
	});
});
