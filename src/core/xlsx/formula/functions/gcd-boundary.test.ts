import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

it.each([
	['GCD(12,18)', 6],
	['GCD(12.9,18.2)', 6],
	['GCD(0,18)', 18],
	['GCD(-1,18)', E.NUM],
	['GCD(NA(),18)', E.NA],
	['GCD(2^53-1,2)', 1],
	['GCD(2^53,2)', 2],
	['GCD(2^53+2,2)', E.NUM],
	['GCD(2,2^53)', 2],
	['GCD(1,2^53)', 1],
	['GCD(B1,2)', E.NUM],
	['GCD(2,B1)', E.NUM],
	['GCD(B1:C1)', E.NUM],
	['GCD(B2:C2)', 2],
	['GCD(B1:C2)', E.NUM],
	['GCD(B2,NA())', E.NA],
	['GCD(NA(),B2)', E.NA],
	['GCD(B1,NA())', E.NA],
	['GCD(NA(),B1)', E.NA],
	['GCD(B1,0)', E.NUM],
	['GCD(B1,1)', E.NUM],
	['GCD(2^54,4)', E.NUM],
	['GCD(2^52,4)', 4],
])('matches native Excel for %s', (formula, expected) => {
	expect(calc(formula, { B1: '=2^53+2', B2: '=2^53', C1: 2, C2: 2 })).toEqual(expected);
});
