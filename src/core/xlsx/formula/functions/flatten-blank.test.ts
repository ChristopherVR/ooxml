import { expect, it } from 'vitest';
import { calc, calcArray, E } from '../test-helpers';

const grid = { A1: 7, B1: null, A2: '=NA()', B2: 8 } as const;

it('returns numeric zero for a retained blank in a TOCOL column', () => {
	expect(calcArray('TOCOL(A1:B2)', grid, 4, 1)).toEqual([[7], [0], [E.NA], [8]]);
	expect(calcArray('TOCOL(A1:B2,2,TRUE)', grid, 3, 1)).toEqual([[7], [0], [8]]);
});

it('returns numeric zero for a retained blank in a TOROW row', () => {
	expect(calcArray('TOROW(A1:B2)', grid, 1, 4)).toEqual([[7, 0, E.NA, 8]]);
	expect(calcArray('TOROW(A1:B2,2,TRUE)', grid, 1, 3)).toEqual([[7, 0, 8]]);
});

it('filters actual blanks and errors before flattening and preserves empty text', () => {
	expect(calcArray('TOROW(A1:B2,1)', grid, 1, 3)).toEqual([[7, E.NA, 8]]);
	expect(calcArray('TOCOL(A1:B2,3,TRUE)', grid, 2, 1)).toEqual([[7], [8]]);
	expect(calcArray('TOROW(A1:B1,1)', { A1: '=""', B1: 9 }, 1, 2)).toEqual([['', 9]]);
});

it.each([
	['COUNT(TOCOL(A1:B2,2))', 3],
	['COUNT(TOROW(A1:B2,2,TRUE))', 3],
	['COUNT(TOCOL(A1:B2,3))', 2],
])('passes the retained zeros into %s', (formula, expected) => {
	expect(calc(formula, grid)).toBe(expected);
});

it('does not turn an empty string into a number for consuming formulas', () => {
	expect(calc('COUNT(TOROW(A1:B1))', { A1: '=""', B1: 9 })).toBe(1);
});
