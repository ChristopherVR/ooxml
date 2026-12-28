import { describe, expect, it } from 'vitest';
import { evaluateVisioFormula, parseVisioFormula } from './formula';
import { comparedTextNumber, visioNumberText } from './formula-number-text';

const value = (source: string) =>
	evaluateVisioFormula(parseVisioFormula(source), () => ({ value: 3, unit: 'length' })).value;

describe('numbers and text in formulas, as Visio 16 gives them', () => {
	it.each([
		[10 / 3, '3.3333333333333'],
		[1e14, '1E14'],
		[123456789, '123456789'],
		[0.000015, '1.5E-5'],
		[-0, '0'],
		[2.5, '2.5'],
		[0.5, '0.5'],
		[0.3, '0.3'],
		[-0.3, '-0.3'],
		[0.06, '0.06'],
		[0.001, '0.001'],
		[0.0001, '0.0001'],
		[0.00005, '5E-5'],
		[100, '100'],
		[1 / 7, '0.14285714285714'],
		[0.999999999999999, '1'],
	])('writes %f as %s', (number, text) => {
		expect(visioNumberText(number)).toBe(text);
	});

	it.each([
		['"a"="b"', 1],
		['"5"<"6"', 1],
		['"TRUE"=1', 1],
		['STRSAME("a","b")', 0],
		['STRSAME("Done","done",TRUE)', 1],
	])('%s is %i', (source, expected) => {
		expect(value(source)).toBe(expected);
	});

	it.each([
		['UPPER("stra\u00dfe \u00e9 \u0131 \u00ff \u03c2")', 'STRA\u00dfE \u00c9 \u0131 \u0178 \u03c2'],
		['LOWER("\u0130 \u0391\u03a3 \u00c9 \u1e9e")', '\u0130 \u03b1\u03c3 \u00e9 \u1e9e'],
	])('changes the case of one letter at a time: %s', (source, text) => {
		expect(value(`STRSAME(${source},"${text}")`)).toBe(1);
	});

	it.each([
		'25%&""',
		'50%*2&""',
		'"Load "&(1+50%)',
		'INT(50%)&"x"',
		'LineWeight&""',
		'(1+FillForegndTrans)&""',
		'FlipX&""',
		'UPPER("\u1fb3")',
		'UPPER("\u10d0")',
	])('does not guess the text of %s', (source) => {
		const formula = parseVisioFormula(`LEN(${source})`);
		expect(() => evaluateVisioFormula(formula, () => ({ value: 1, unit: 'scalar' }))).toThrow(
			/unit of its own|rare letter/,
		);
	});

	it('bounds text that replaces every letter of another', () => {
		const long = 'REPT("a",4000)';
		expect(value(`LEN(SUBSTITUTE(${long},"a","b"))`)).toBe(4000);
		expect(() => value(`LEN(SUBSTITUTE(${long},"a",${long}))`)).toThrow(/text limit/);
	});

	it('reads a long run of digits in one pass', () => {
		const start = performance.now();
		expect(() => comparedTextNumber(`${'1'.repeat(200_000)}x`)).toThrow(/formula of its own/);
		expect(performance.now() - start).toBeLessThan(500);
		expect(comparedTextNumber('12.')).toBe(12);
	});

	it('does not guess what text that may be a formula counts as', () => {
		expect(comparedTextNumber('New order')).toBe(0);
		for (const text of ['5x', 'Width', '1+1', '('.repeat(100_000), `${'a '.repeat(50_000)}!`])
			expect(() => comparedTextNumber(text)).toThrow(/formula of its own/);
	});
});
