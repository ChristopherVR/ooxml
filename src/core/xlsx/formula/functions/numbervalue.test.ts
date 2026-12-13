import { describe, expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

describe('NUMBERVALUE explicit separators and formatted text', () => {
	it.each([
		['NUMBERVALUE("12",".",".")', E.VALUE],
		['NUMBERVALUE("","x","x")', E.VALUE],
		['NUMBERVALUE("1.5","",",")', E.VALUE],
		['NUMBERVALUE("1.2",".","")', E.VALUE],
		['NUMBERVALUE("1.5",,",")', E.VALUE],
		['NUMBERVALUE("1.2",".",)', E.VALUE],
		['NUMBERVALUE("1,5",",")', 1.5],
		['NUMBERVALUE("1.234,5",",")', 1234.5],
		['NUMBERVALUE("1.23x5","x")', E.VALUE],
		['NUMBERVALUE("12,,34",".",",")', 1234],
		['NUMBERVALUE(",123",".",",")', 123],
		['NUMBERVALUE("1.2,3",".",",")', E.VALUE],
		['NUMBERVALUE("1.2.3",".",",")', E.VALUE],
		['NUMBERVALUE("1.2",","," ")', 1.2],
		['NUMBERVALUE("1.2",",",".")', 12],
		['NUMBERVALUE("1.2",".-",",+")', 1.2],
		['NUMBERVALUE("1e,3",".",",")', 1000],
		['NUMBERVALUE("1e-3",".",",")', 0.001],
		['NUMBERVALUE("%%")', 0],
		['NUMBERVALUE(",")', 0],
		['NUMBERVALUE("3 % %")', 0.0003],
		['NUMBERVALUE("3%+2")', E.VALUE],
		['NUMBERVALUE("1"&CHAR(9)&"2")', 12],
		['NUMBERVALUE("1"&CHAR(10)&"2")', 12],
		['NUMBERVALUE("1"&CHAR(13)&"2")', 12],
		['NUMBERVALUE("1"&CHAR(11)&"2")', E.VALUE],
		['NUMBERVALUE("1"&CHAR(160)&"2")', E.VALUE],
		['NUMBERVALUE("1"&CHAR(160)&"2",".",CHAR(160))', 12],
		['NUMBERVALUE("1"&UNICHAR(8239)&"2")', E.VALUE],
		['NUMBERVALUE("1"&UNICHAR(8239)&"2",".",UNICHAR(8239))', 12],
		['NUMBERVALUE("(123)")', -123],
		['NUMBERVALUE("(1,234.5)")', -1234.5],
		['NUMBERVALUE("(123%)%")', -0.0123],
		['NUMBERVALUE("(%3)")', -0.03],
		['NUMBERVALUE("(%)")', E.VALUE],
		['NUMBERVALUE("(-123)")', E.VALUE],
		['NUMBERVALUE("123-")', E.VALUE],
		['NUMBERVALUE("3%2","$","%")', 32],
		['NUMBERVALUE("3%2","%","$")', 3.2],
		['NUMBERVALUE("%3","%","$")', 0.3],
		['NUMBERVALUE(123.45,",",".")', 12345],
		['NUMBERVALUE(FALSE,".",",")', E.VALUE],
		['NUMBERVALUE(NA(),".",",")', E.NA],
		['NUMBERVALUE("5",NA(),",")', E.NA],
	] as const)('matches desktop Excel for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});
	it('handles a long percentage suffix without overflowing the scale first', () => {
		expect(calc('NUMBERVALUE("1E+307"&REPT("%",155))')).toBeCloseTo(0.001, 14);
	});
});
