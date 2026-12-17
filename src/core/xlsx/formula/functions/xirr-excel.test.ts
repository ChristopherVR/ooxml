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

const YEARLY = '{40000,40365,40730,41095,41460,41825}';
/**
 * Schedules and guesses (`null`: none given) where Excel's solver still ends differently from the
 * engine's: a guess on the other side of zero from the rate, a schedule with two rates, and guesses
 * far from the rate. Open in `docs/project/parity-checklist.md`; move a case out when it matches.
 */
const OPEN: [string, (number | null)[]][] = [
	['I1:I5000,J1:J5000', [-0.5]],
	['{-100,120},{40000,40365}', [-0.99, -0.9, -0.5]],
	[
		'{-100,230,-132},{40000,40365,40730}',
		[null, -0.99, -0.9, -0.5, 0, 0.05, 0.15, 0.25, 0.5, 1, 2, 5, 10],
	],
	[`{-1000,100,100,100,100,1100},${YEARLY}`, [-0.99, -0.9, -0.5]],
	[`{-100,10,10,10,10,10},${YEARLY}`, [1, 2, 100, 1000]],
	['{100,-50,-60},{40000,40365,40730}', [-0.99, -0.9, -0.5]],
];
const open = new Set(
	OPEN.flatMap(([args, guesses]) =>
		guesses.map((guess) => `=XIRR(${args}${guess === null ? '' : `,${guess}`})`),
	),
);

function matches(value: CellValue, excel: (typeof recorded.cases)[number]): boolean {
	if (excel.type === 'error') return typeof value === 'object' && value?.error === excel.value;
	if (typeof value !== 'number' || typeof excel.value !== 'number') return false;
	// Excel stops within about 1e-8 of the rate; a leading-zero result is its exact halved guess.
	return Math.abs(value - excel.value) <= (Math.abs(excel.value) < 1e-6 ? 1e-15 : 1e-7);
}

it('returns what Excel 16 returns for every recorded XIRR case outside the open list', () => {
	const cells: Record<string, CellSpec> = { ...recorded.cells };
	recorded.cases.forEach((c, i) => (cells[`Z${i + 1}`] = c.formula as CellSpec));
	const workbook = book(cells);
	engine(workbook).recalculateAll();
	const differing = recorded.cases.filter((c, i) => !matches(get(workbook, `Z${i + 1}`), c));
	expect(differing.map((c) => c.formula).sort()).toEqual([...open].sort());
	expect(recorded.cases.length).toBe(228);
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
