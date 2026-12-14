import { it, expect } from 'vitest';
import { calc, E } from '../test-helpers';

it.each([
	['FACTDOUBLE(TRUE)', E.VALUE],
	['FACTDOUBLE(FALSE)', E.VALUE],
	['FACTDOUBLE(A1)', E.VALUE],
	['FACTDOUBLE(A2)', E.VALUE],
	['FACTDOUBLE(A3)', 48],
	['FACTDOUBLE(A4)', 1],
	['FACTDOUBLE(A5)', 1],
	['FACTDOUBLE(-1.1)', E.NUM],
	['FACTDOUBLE(-1)', 1],
	['FACTDOUBLE(-0.1)', 1],
	['FACTDOUBLE(0)', 1],
	['FACTDOUBLE(7)', 105],
	['FACTDOUBLE("bad")', E.VALUE],
	['FACTDOUBLE(NA())', E.NA],
	['FACTDOUBLE(1/0)', E.DIV0],
])('matches native Excel for %s', (formula, expected) => {
	expect(calc(formula, { A1: true, A2: false, A3: '6.9', A4: '-0.1' })).toEqual(expected);
});
