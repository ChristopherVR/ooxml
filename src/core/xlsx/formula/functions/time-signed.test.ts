import { expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

it.each([
	['TIME(0,0,-0.1)', E.NUM],
	['TIME(0,-0.1,0)', E.NUM],
	['TIME(-0.1,0,0)', E.NUM],
	['TIME(-0.5,30,0)', E.NUM],
	['TIME(-0.5,60,0)', 0],
	['TIME(1,-59.9,0)', 0],
	['TIME(1,-60.1,1)', E.NUM],
	['TIME(1,-60,0.1)', 0],
	['TIME(1,-30.5,0)', 1740],
	['TIME(1,-30,-0.5)', 1799],
	['TIME(1,0,-0.5)', 3599],
	['TIME(0,1,-59.5)', 0],
	['TIME(0,0,-0)', 0],
	['TIME(32767.9,0,0)', 25200],
	['TIME(32768,0,0)', E.NUM],
	['TIME(32767,-32767.9,0)', 46320],
	['TIME(32767,-32768,0)', 46320],
	['TIME(32767,-32768.1,0)', E.NUM],
	['TIME(32767,0,-32768)', 78832],
	['TIME(32767,0,-50000)', E.NUM],
	['TIME(25,61,61)', 7321],
	['TIME(1.9,1.9,1.9)', 3661],
	['TIME(0,0,0.9)', 0],
	['TIME(TRUE,0,0)', 3600],
	['TIME("1.9",0,0)', 3600],
	['TIME("bad",0,0)', E.VALUE],
	['TIME(1,,30)', 3630],
	['TIME(0,1/0,0)', E.DIV0],
	['TIME(0,0,NA())', E.NA],
])('matches the Excel 16 signed TIME result for %s', (formula, expected) => {
	const result = calc(formula);
	expect(typeof result === 'number' ? Math.round(result * 86_400) : result).toEqual(expected);
});

it.each([
	['TIME(25,61,61)', 0.0847337962962964],
	['TIME(32767.9,0,0)', 0.29166666666674246],
	['TIME(32767,-32768,0)', 0.5361111111110404],
	['TIME(32767,0,-32768)', 0.9124074074074997],
])('preserves Excel 16 rounding after wrapping whole days for %s', (formula, expected) => {
	expect(calc(formula)).toBe(expected);
});
