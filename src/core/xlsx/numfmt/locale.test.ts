import { describe, expect, it } from 'vitest';
import { BUILTIN_NUMBER_FORMATS } from './builtins';
import { formatValue } from './format';
import { numberFormatLocale } from './locale';

// 2026-12-03, a Thursday.
const DATE = 46359;
const de = numberFormatLocale('de-DE')!;
const show = (value: number, format: string, locale = de) =>
	formatValue(value, format, { locale }).text;

describe('numberFormatLocale', () => {
	it('reads the separators, short date and names from Intl', () => {
		expect(de).toMatchObject({ decimal: ',', group: '.', shortDate: 'dd"."mm"."yyyy' });
		expect(de.months[11]).toBe('Dezember');
		expect(de.days[4]).toBe('Donnerstag');
		expect(numberFormatLocale('en-GB')?.shortDate).toBe('dd/mm/yyyy');
		expect(numberFormatLocale('ja-JP')?.shortDate).toBe('yyyy/mm/dd');
	});

	it('resolves en-US to what the formats show without a locale', () => {
		const en = numberFormatLocale('en-US')!;
		expect(en).toMatchObject({ decimal: '.', group: ',', shortDate: 'm/d/yyyy' });
		for (const id of [2, 3, 4, 10, 14, 15, 16, 17, 22, 39, 43])
			for (const value of [1800, -1234.5, 0.125, DATE + 0.75]) {
				const format = BUILTIN_NUMBER_FORMATS[id]!;
				expect(show(value, format, en)).toBe(formatValue(value, format).text);
			}
		for (const format of ['General', 'mmm mmmm ddd dddd', 'mmmmm'])
			expect(show(DATE + 0.5, format, en)).toBe(formatValue(DATE + 0.5, format).text);
	});

	it('returns undefined for a tag Intl rejects', () => {
		expect(numberFormatLocale('not a locale!')).toBeUndefined();
	});
});

describe('formatValue with a locale', () => {
	it('uses the locale separators for built-in and custom number formats', () => {
		expect(show(1800, BUILTIN_NUMBER_FORMATS[4]!)).toBe('1.800,00');
		expect(show(1800, BUILTIN_NUMBER_FORMATS[3]!)).toBe('1.800');
		expect(show(1.5, BUILTIN_NUMBER_FORMATS[2]!)).toBe('1,50');
		expect(show(0.1234, BUILTIN_NUMBER_FORMATS[10]!)).toBe('12,34%');
		expect(show(-1234567.891, '#,##0.000')).toBe('-1.234.567,891');
		expect(show(12345, '0.00E+00')).toBe('1,23E+04');
		expect(show(1.5, 'General')).toBe('1,5');
		expect(show(1800, '#,##0.00 "EUR"')).toBe('1.800,00 EUR');
	});

	it('shows built-in format 14 and 22 as the locale short date', () => {
		expect(show(DATE, BUILTIN_NUMBER_FORMATS[14]!)).toBe('03.12.2026');
		expect(show(DATE + 0.5, BUILTIN_NUMBER_FORMATS[22]!)).toBe('03.12.2026 12:00');
		expect(show(DATE, BUILTIN_NUMBER_FORMATS[14]!, numberFormatLocale('en-GB'))).toBe('03/12/2026');
	});

	it('keeps explicit date formats and quoted literals', () => {
		expect(show(DATE, 'dd/mm/yyyy')).toBe('03/12/2026');
		expect(show(DATE, 'yyyy-mm-dd')).toBe('2026-12-03');
		expect(show(15, '0"."0')).toBe('1.5');
		expect(show(15, '0\\,0')).toBe('1,5');
	});

	it('localises month and weekday names', () => {
		expect(show(DATE, 'dddd, d. mmmm yyyy')).toBe('Donnerstag, 3. Dezember 2026');
		expect(show(DATE, 'mmmmm')).toBe('D');
		expect(show(DATE, 'ddd mmm', numberFormatLocale('fr-FR'))).toBe('jeu. déc.');
	});

	it('fits a narrow column with the localised text', () => {
		const date = BUILTIN_NUMBER_FORMATS[14]!;
		expect(formatValue(DATE, date, { width: 9 }).text).toBe('12/3/2026');
		expect(formatValue(DATE, date, { width: 9, locale: de }).text).toBe('#########');
		expect(formatValue(DATE, date, { width: 10, locale: de }).text).toBe('03.12.2026');
		expect(formatValue(1234.5, 'General', { width: 6, locale: de }).text).toBe('1234,5');
	});
});
