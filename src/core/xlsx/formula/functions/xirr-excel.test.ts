// XIRR against Excel 16 (scripts/office/xlsx/record-xlsx-xirr.ps1): leading zero or blank cash
// flows, starting guesses, several roots, multi-area and large references.
import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { CellValue } from '../../model';
import { book, type CellSpec, engine, get } from '../test-helpers';

const recorded = JSON.parse(
	readFileSync(new URL('../__fixtures__/excel-xirr.json', import.meta.url), 'utf8'),
) as {
	cells: Record<string, number>;
	cases: { formula: string; value: number | string; type: 'number' | 'error' }[];
};

/** 1,412 more schedules and guesses (`record-xlsx-xirr-search.ps1`): `[formula, result]`. */
const search = JSON.parse(
	readFileSync(new URL('../__fixtures__/excel-xirr-search.json', import.meta.url), 'utf8'),
) as { cases: [string, number | string][] };

/**
 * Where the engine ends differently on purpose or by rounding. A guess of 100% or more on a schedule
 * that loses money is `#NUM!` in Excel too, unless every flow is whole years from the first: Excel
 * then discounts at a negative base, and mostly returns a rate below -100%. The other two are a
 * guess that is itself a rate of the schedule, and a rate of 3E+22.
 */
const DIFFERENT = [
	...[7, 250].map((guess) => `{-5,10.5,-1,-6},{40000,40365,40730,41095},${guess}`),
	...[1.2, 7, 250].map((guess) => `{100,-20,-20},{40000,40365,40730},${guess}`),
	...[1.05, 1.3, 1.6, 2, 3, 30].map((guess) => `{-100,40,40},{40000,40365,40730},${guess}`),
	'{-1000,3700,-4500,1800},{40000,40365,40730,41095},0.2',
	'{-1,3E+22},{40000,40365},7',
].map((args) => `=XIRR(${args})`);

function matches(value: CellValue, excel: (typeof recorded.cases)[number]): boolean {
	if (excel.type === 'error') return typeof value === 'object' && value?.error === excel.value;
	if (typeof value !== 'number' || typeof excel.value !== 'number') return false;
	// Excel stops within about 1e-8 of the rate; a leading-zero result is its exact halved guess.
	return Math.abs(value - excel.value) <= (Math.abs(excel.value) < 1e-6 ? 1e-15 : 1e-7);
}

it('returns what Excel 16 returns for every recorded XIRR case', () => {
	const cells: Record<string, CellSpec> = { ...recorded.cells };
	recorded.cases.forEach((c, i) => (cells[`Z${i + 1}`] = c.formula as CellSpec));
	const workbook = book(cells);
	engine(workbook).recalculateAll();
	const differing = recorded.cases.filter((c, i) => !matches(get(workbook, `Z${i + 1}`), c));
	expect(differing.map((c) => c.formula)).toEqual([]);
	expect(recorded.cases.length).toBe(228);
});

it('searches from the guess as Excel 16 does: gains, losses, several rates and no rate', () => {
	const cells: Record<string, CellSpec> = {};
	search.cases.forEach(([formula], i) => (cells[`A${i + 1}`] = formula as CellSpec));
	const workbook = book(cells);
	engine(workbook).recalculateAll();
	const differing = search.cases.filter(([, excel], i) => {
		const value = get(workbook, `A${i + 1}`);
		if (typeof excel === 'string') return !(typeof value === 'object' && value?.error === excel);
		return !(typeof value === 'number' && Math.abs(value - excel) <= 2e-8 * (1 + Math.abs(excel)));
	});
	expect(differing.map(([formula]) => formula).sort()).toEqual([...DIFFERENT].sort());
});

it.each([
	['a loss of 80%', '{-100,20},{40000,40365}', -0.8],
	['a loss of 99%', '{-100,1},{40000,40365}', -0.99],
	['half the money lost in a month', '{-100,50},{40000,40030}', 0.5 ** (365 / 30) - 1],
])('finds %s from the default guess', (_name, args, rate) => {
	const workbook = book({ A1: `=XIRR(${args})` });
	engine(workbook).recalculateAll();
	expect(get(workbook, 'A1')).toBeCloseTo(rate, 10);
});

it('finds the financial root for a small return over a long holding period', () => {
	const workbook = book({ A1: '=XIRR({-100,101},{40000,76500},0.05)' });
	engine(workbook).recalculateAll();
	const rate = get(workbook, 'A1');
	expect(rate).toBeTypeOf('number');
	if (typeof rate !== 'number') throw new Error('Expected a numeric rate');
	const discounted = 101 / (1 + rate) ** 100;
	expect(Math.abs(discounted - 100) / (discounted + 100)).toBeLessThan(1e-10);
});
