import { expect, it } from 'vitest';
import { calc } from '../test-helpers';

// Same formulas in desktop Excel: a blank cell is 0, and an empty format drops a number but keeps text.
it.each([
	['TEXT(Z9,"0.0")', '0.0'],
	['TEXT(Z9,"#,##0.00")', '0.00'],
	['TEXT(Z9,"@")', '0'],
	['TEXT(Z9,"0;-0;""zero""")', 'zero'],
	['TEXT(1234.5,"")', ''],
	['TEXT(1234.5,Z9)', ''],
	['TEXT(-5,"")', '-'],
	['TEXT(Z9,"")', ''],
	['TEXT("abc","")', 'abc'],
	['TEXT("abc",Z9)', 'abc'],
	['TEXT(TRUE,"")', 'TRUE'],
])('%s is %j', (formula, expected) => {
	expect(calc(formula)).toBe(expected);
});
