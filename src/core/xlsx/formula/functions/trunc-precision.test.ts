import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

it.each([
	['TRUNC(123.45,-307)', 0],
	['TRUNC(123.45,-308)', 0],
	['TRUNC(123.45,-309)', 0],
	['TRUNC(123.45,-310)', 0],
	['TRUNC(0,-309)', 0],
	['TRUNC(-123.45,-309)', 0],
	['TRUNC(123.45,2)', 123.45],
	['TRUNC(-123.45,1)', -123.4],
	['TRUNC(123.45,-1)', 120],
	['TRUNC(-123.45,-2)', -100],
	['TRUNC(123.45,309)', 123.45],
	['TRUNC(NA(),-309)', E.NA],
	['TRUNC(123.45,1/0)', E.DIV0],
	['TRUNC(123.45,"bad")', E.VALUE],
])('matches native Excel for %s', (formula, expected) => {
	expect(calc(formula)).toEqual(expected);
});
