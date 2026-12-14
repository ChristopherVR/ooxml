import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

it.each([
	['QUOTIENT(TRUE,1)', E.VALUE],
	['QUOTIENT(FALSE,1)', E.VALUE],
	['QUOTIENT(5,TRUE)', E.VALUE],
	['QUOTIENT(5,FALSE)', E.VALUE],
	['QUOTIENT(B1,1)', E.VALUE],
	['QUOTIENT(B2,1)', E.VALUE],
	['QUOTIENT(5,B1)', E.VALUE],
	['QUOTIENT(5,B2)', E.VALUE],
	['QUOTIENT(TRUE,0)', E.VALUE],
	['QUOTIENT(TRUE,NA())', E.VALUE],
	['QUOTIENT(NA(),TRUE)', E.NA],
	['QUOTIENT(FALSE,1/0)', E.VALUE],
	['QUOTIENT(1/0,FALSE)', E.DIV0],
	['QUOTIENT("5","2")', 2],
	['QUOTIENT(B3,2)', 2],
	['QUOTIENT(5,B4)', 2],
	['QUOTIENT(B5,2)', 0],
	['QUOTIENT(5,B5)', E.DIV0],
	['QUOTIENT(0.3,0.1)', 2],
	['QUOTIENT(0.6,0.1)', 5],
	['QUOTIENT(0.7,0.1)', 6],
	['QUOTIENT(0.30000000000001,0.1)', 3],
	['QUOTIENT(-0.3,0.1)', -2],
	['QUOTIENT(10,3)', 3],
	['QUOTIENT(-10,3)', -3],
	['QUOTIENT(0,-1)', 0],
	['QUOTIENT(1E300,1E-20)', E.NUM],
	['QUOTIENT("no",2)', E.VALUE],
])('matches native Excel for %s', (formula, expected) => {
	expect(calc(formula, { B1: true, B2: false, B3: '5', B4: '2' })).toEqual(expected);
});
