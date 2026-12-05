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
		// Excel under fr-FR regional settings: `jeu déc`, without the stops of CLDR and Windows.
		expect(show(DATE, 'ddd mmm', numberFormatLocale('fr-FR'))).toBe('jeu déc');
		expect(show(DATE, 'mmmm', numberFormatLocale('it-IT'))).toBe('dicembre');
	});

	it('drops the full stop that closes an abbreviated name in the locales measured in Excel', () => {
		// Excel's `ddd mmm` of 2001-02-01 under each locale's regional settings.
		const shown = (tag: string) => show(36923, 'ddd mmm', numberFormatLocale(tag));
		expect(shown('fr-FR')).toBe('jeu févr');
		expect(shown('pt-BR')).toBe('qui fev');
		expect(shown('pl-PL')).toBe('czw lut');
		expect(shown('de-DE')).toBe('Do Feb');
		expect(shown('de-CH')).toBe('Do Feb');
		// 2001-07-09.
		expect(show(37081, 'mmm', numberFormatLocale('pt-BR'))).toBe('jul');
		// Not measured: the CLDR name keeps its stop.
		expect(shown('fr-CA')).toMatch(/\.$/u);
	});
});

describe('built-in day and month formats with a locale', () => {
	// 2001-02-01 at 08:05.
	const FEB_1 = 36923 + (8 * 60 + 5) / 1440;
	const shown = (tag: string, id: number) =>
		show(FEB_1, BUILTIN_NUMBER_FORMATS[id]!, numberFormatLocale(tag));

	it('pads the day of formats 15 and 16 where the short date pads it', () => {
		expect([15, 16, 17].map((id) => shown('it-IT', id))).toEqual(['01-feb-01', '01-feb', 'feb-01']);
		expect([15, 16, 17].map((id) => shown('en-GB', id))).toEqual(['01-Feb-01', '01-Feb', 'Feb-01']);
		expect([15, 16, 17].map((id) => shown('en-US', id))).toEqual(['1-Feb-01', '1-Feb', 'Feb-01']);
	});

	it('separates the parts the way Excel does in the measured locales', () => {
		expect([15, 16, 17].map((id) => shown('pl-PL', id))).toEqual(['1.lut.01', '1.lut', 'lut.01']);
		expect([15, 16, 17].map((id) => shown('fi-FI', id))).toEqual([
			'1.helmi.01',
			'1.helmi',
			'helmi.01',
		]);
		expect([15, 16, 17].map((id) => shown('pt-BR', id))).toEqual(['01/fev/01', '01/fev', 'fev/01']);
	});

	it('shows formats 15 to 17 the German way in de-DE and de-CH', () => {
		for (const tag of ['de-DE', 'de-CH'])
			expect([15, 16, 17].map((id) => shown(tag, id))).toEqual(['01. Feb 01', '01. Feb', 'Feb 01']);
	});

	it('pads the hour of format 22 where the short time pads it', () => {
		expect(shown('de-DE', 22)).toBe('01.02.2001 08:05');
		expect(shown('en-US', 22)).toBe('2/1/2001 8:05');
	});

	it('shows format 22 with h:mm for a locale object built without a short time', () => {
		const { tag, decimal, group, shortDate, months, monthsShort, days, daysShort } = de;
		const built = { tag, decimal, group, shortDate, months, monthsShort, days, daysShort };
		expect(show(FEB_1, BUILTIN_NUMBER_FORMATS[22]!, built)).toBe('01.02.2001 8:05');
	});

	it('fits a narrow column with the localised text', () => {
		const date = BUILTIN_NUMBER_FORMATS[14]!;
		expect(formatValue(DATE, date, { width: 9 }).text).toBe('12/3/2026');
		expect(formatValue(DATE, date, { width: 9, locale: de }).text).toBe('#########');
		expect(formatValue(DATE, date, { width: 10, locale: de }).text).toBe('03.12.2026');
		expect(formatValue(1234.5, 'General', { width: 6, locale: de }).text).toBe('1234,5');
	});
});
