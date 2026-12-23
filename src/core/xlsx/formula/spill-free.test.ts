import { expect, it } from 'vitest';
import type { FormulaNode } from './graph';
import { parseFormula } from './parser';
import { isSpillFree } from './spill-free';

const free = (formula: string, more: Partial<FormulaNode> = {}): boolean =>
	isSpillFree({ ast: parseFormula(formula), ...more } as FormulaNode);

it('knows the formulas that give one value', () => {
	for (const formula of [
		'A1+B2*2',
		'-A1%',
		'SUM(A1:B9)+MAX(C:C)',
		'IF(A1>2,ROUND(B1,2),"x")',
		'VLOOKUP(A1,B1:C9,2,FALSE)',
		'INDEX(A1:A9,3)',
		'INDEX(A1:A9,MATCH(B1,C1:C9,0))',
		'@A1:A9',
	])
		expect(free(formula), formula).toBe(true);
});

it('takes everything else as able to spill', () => {
	for (const formula of [
		'A1:A9',
		'A1:A9*2',
		'A1#',
		'SEQUENCE(3)',
		'ABS(A1:A3)',
		'SUM(1,2)+A1:A2',
		'VLOOKUP(A1:A3,B1:C9,2,FALSE)',
		'INDEX(A1:B9,2,0)',
		'INDEX(A1:A9,B1)',
		'INDIRECT("A1")',
		'OFFSET(A1,1,0)',
		'SomeName',
		'{1,2}',
	])
		expect(free(formula), formula).toBe(false);
});

it('takes a formula held to its cell or fixed range as unable to spill', () => {
	expect(free('A1:A9', { legacy: true })).toBe(true);
	const range = { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } };
	expect(free('SEQUENCE(9)', { arrayRange: range })).toBe(true);
});
