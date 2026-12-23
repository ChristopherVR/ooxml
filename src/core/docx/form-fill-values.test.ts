import { describe, expect, it } from 'vitest';
import { formatNumber, formatTypedFormText, formNumber } from './form-fill-values';

const typed = (format: string, text: string, locale = 'en-US') =>
	formatTypedFormText({ type: 'date', format }, text, locale);

describe('typed dates and times in a legacy text field', () => {
	it('formats a date in the order of its picture', () => {
		expect(typed('MMMM d, yyyy', '2/3/2026')).toBe('February 3, 2026');
		expect(typed('dd-MM-yyyy', '3/2/2026')).toBe('03-02-2026');
		expect(typed('yyyy-MM-dd', '2026-02-03')).toBeUndefined();
	});

	it('formats a time, and a date with a time', () => {
		expect(typed('HH:mm', '1:05 pm')).toBe('13:05');
		expect(typed('HH:mm:ss', '9:05')).toBe('09:05:00');
		expect(typed('yyyy-MM-dd HH:mm', '2026/2/3 9:05')).toBe('2026-02-03 09:05');
		expect(typed("yyyy-MM-dd 'at' HH:mm", '2026-02-03  12:30 AM')).toBe('2026-02-03 at 00:30');
	});

	it('leaves text whose parts are not those of the picture', () => {
		for (const [format, text] of [
			['HH:mm', '2026-02-03'],
			['yyyy-MM-dd', '2026-02-03 9:05'],
			['yyyy-MM-dd HH:mm', '2026/2/3'],
			// Rewriting these would lose what was typed.
			['HH:mm', '9:05:30'],
			['HH:mm', '25:00'],
			['HH:mm', '13:00 pm'],
			['MMMM yyyy', '2026/2/3'],
			['yyyy-MM-dd q', '2026/2/3'],
			['yyyy-MM-dd HH:mm', ' '.repeat(100_000) + 'x'],
		] as const)
			expect(typed(format, text), `${format} ${text.slice(0, 20)}`).toBeUndefined();
	});
});

describe('number pictures (ECMA-376 Part 1, 17.16.4.2)', () => {
	it.each([
		// The examples of the standard, without the spaces it puts for the places a number lacks.
		['x##', 222492, '492'],
		['0.00x', 0.125, '0.125'],
		['.x', 0.75, '.8'],
		['-##', -80, '-80'],
		['+##', 10, '+10'],
		['+##', -10, '-10'],
		// A sign that is not needed leaves a space.
		['-##', 80, ' 80'],
		['+##', 0, ' 0'],
		['0.00-', -5, '5.00-'],
		['x,###', 1234567, '4,567'],
		['x##', 1005, '005'],
		['$#,##0.00;-$#,##0.00', -1234.5, '-$1,234.50'],
		["'x-ray + '0", 3, 'x-ray + 3'],
		['#,##0.00', 1.5, '1.50'],
		// An x in a word is text, as it was before x had a meaning.
		['Tax 0.00', 5, 'Tax 5.00'],
		['0.0xEUR', 5, '5.00EUR'],
	])('writes %s for %d', (picture, value, shown) => {
		expect(formatNumber(value, picture, 'en-US')).toBe(shown);
	});

	it('takes the separators of the language', () => {
		expect(formatNumber(1234.56, '+#.##0,0x', 'de-DE')).toBe('+1.234,56');
	});

	it('leaves a picture whose meaning is not known', () => {
		for (const picture of ['0-0', '0.x0', '0.#x', '+', '0.0.0'])
			expect(formatNumber(5, picture), picture).toBeUndefined();
		// Nothing would be left of the zero.
		expect(formatNumber(0, '.##')).toBeUndefined();
	});

	it('reads its own signs again', () => {
		expect(formNumber('+$5')).toBe(5);
		expect(formNumber('$+5.00', '$+0.00')).toBe(5);
		expect(formNumber('$ 5.00', '$-0.00')).toBe(5);
		expect(formNumber('$-5.00', '$-0.00')).toBe(-5);
		for (const text of ['--5', '+$+5', '(-5)']) expect(formNumber(text), text).toBeUndefined();
	});

	it('writes a typed number once', () => {
		const number = (text: string) =>
			formatTypedFormText({ type: 'number', format: '+0.00' }, text, 'en-US');
		expect(number('12')).toBe('+12.00');
		expect(number('+12.00')).toBeUndefined();
	});
});
