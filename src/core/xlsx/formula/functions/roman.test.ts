import { createHash } from 'node:crypto';
import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';
import { romanNumeral } from './roman';

it.each([
	['ROMAN(499)', 'CDXCIX'],
	['ROMAN(499,0)', 'CDXCIX'],
	['ROMAN(499,1)', 'LDVLIV'],
	['ROMAN(499,2)', 'XDIX'],
	['ROMAN(499,3)', 'VDIV'],
	['ROMAN(499,4)', 'ID'],
	['ROMAN(499,TRUE)', 'CDXCIX'],
	['ROMAN(499,FALSE)', 'ID'],
	['ROMAN(499,B2)', 'ID'],
	['ROMAN(499,2.5)', 'XDIX'],
	['ROMAN(499,4.9)', 'ID'],
	['ROMAN(499,-0.1)', 'CDXCIX'],
	['ROMAN(499,"2")', 'XDIX'],
	['ROMAN(499,)', 'CDXCIX'],
	['ROMAN(499,B1)', 'CDXCIX'],
	['ROMAN(499,5)', E.VALUE],
	['ROMAN(499,-1)', E.VALUE],
	['ROMAN(499,NA())', E.NA],
	['ROMAN(499,1/0)', E.DIV0],
	['ROMAN(6,4)', 'VI'],
	['ROMAN(944,4)', 'CMXLIV'],
	['ROMAN(0,4)', ''],
	['ROMAN(-0.1,4)', ''],
	['ROMAN(3999.9,4)', 'MMMIM'],
])('matches native Excel for %s', (formula, expected) => {
	expect(calc(formula, { B2: false })).toEqual(expected);
});

// Excel 16.0 build 20625: UTF-8 rows for 0–3999, each followed by LF.
it.each([
	[0, '4d7f702e0c08cfb544a1a20154346dd1f31a91875a48b04f4591e3ff96f0eed0'],
	[1, 'ed679ee5d9579ec4a9ec9cb9b819b40966069de90b92f71986c2c31fed4e4cdc'],
	[2, 'f039e2cc813228593d641a4f25f5c92a02ea5395d58554ec65b21b13b46bc0f8'],
	[3, '79fc7b42b5748beb5278160e5585d3d6a972c640bc9da242cb1974cbdb6974e3'],
	[4, 'cd01e2cff040c3ae0b37f7acb317c20f548a167975f4a20881d044459838998f'],
] as const)('matches all 4000 native Excel values for form %s', (form, expected) => {
	const hash = createHash('sha256');
	for (let number = 0; number < 4000; number++) hash.update(romanNumeral(number, form) + '\n');
	expect(hash.digest('hex')).toBe(expected);
});
