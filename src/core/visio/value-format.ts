import { formatDatePicture } from '../text/date-picture';
import { visioIsoDateSerial } from './date-cache';
import type { VisioFormulaUnit } from './formula';
import { proofingLanguages } from './languages';
import { fractionalFieldNumber } from './text-field-fraction';

/**
 * How Visio writes a value: the only place that knows its number pictures, units and codes. Text
 * fields, Shape Data and the FORMAT functions of formulas all come here (`own-field-value-native.md`).
 */

/** Display units by their name in U: dimension, size in inches or radians, and Visio's label. */
const UNITS: Record<string, readonly [VisioFormulaUnit, number, string]> = {
	NUM: ['scalar', 1, ''],
	BOOL: ['scalar', 1, ''],
	PER: ['scalar', 0.01, '%'],
	IN: ['length', 1, ' in.'],
	IN_F: ['length', 1, ' in.'],
	MM: ['length', 1 / 25.4, ' mm.'],
	CM: ['length', 1 / 2.54, ' cm.'],
	M: ['length', 100 / 2.54, ' m'],
	FT: ['length', 12, ' ft.'],
	PT: ['length', 1 / 72, ' pt.'],
	DEG: ['angle', Math.PI / 180, ' deg.'],
	RAD: ['angle', 1, ' rad.'],
	AC: ['scalar', 6_272_640, ' acres'],
};
export const visioDisplayUnit = (name = 'NUM') =>
	Object.hasOwn(UNITS, name.toUpperCase()) ? UNITS[name.toUpperCase()] : undefined;

/** The unit to write a formula's result in: the cell's own, where that measures the same thing. */
export function visioResultUnit(
	name: string | undefined,
	dimension: VisioFormulaUnit,
): string | undefined {
	const own = /^(?:DL|DP|F_I)$/.test(name ?? '')
		? 'length'
		: visioDisplayUnit(name === 'DA' ? 'DEG' : name)?.[0];
	if (own === dimension) return name;
	return { length: 'IN', angle: 'DEG' }[dimension as string];
}

/** The digits of a number by a picture of `0`, `#`, `,` and `.`; undefined for any other picture. */
export function writeVisioNumber(value: number, picture: string): string | undefined {
	const match = /^([#,0]+)(?:\.([0#]*))?$/.exec(picture);
	if (!match || !Number.isFinite(value)) return undefined;
	const whole = match[1]!,
		least = match[2]?.replaceAll('#', '').length ?? 0,
		most = Math.min(14, match[2]?.length ?? 0);
	let text: string;
	if (most > 9)
		// Long pictures show the binary noise of a number, as Visio does.
		text = Math.abs(value).toFixed(most);
	else {
		// Half away from zero. Shifting the decimal digits avoids binary errors, and a half that a
		// conversion of units only just missed still counts as one.
		const [coefficient, exponent = '0'] = Math.abs(value).toString().split('e');
		const shifted = Number(`${coefficient}e${Number(exponent) + most}`);
		const rounded = Math.floor(shifted + 0.5 + Math.min(1e-9, shifted * 1e-14));
		text = (rounded / 10 ** most).toFixed(most);
	}
	let [digits = '', decimals = ''] = text.split('.');
	while (decimals.length > least && decimals.endsWith('0')) decimals = decimals.slice(0, -1);
	digits = digits.replace(/^0+/, '').padStart(whole.replace(/[^0]/g, '').length, '0');
	if (whole.includes(',')) digits = digits.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
	const sign = value < 0 && /[1-9]/.test(digits + decimals) ? '-' : '';
	return sign + digits + (decimals && `.${decimals}`);
}

function feetAndInches(
	value: number,
	inches: (rest: number) => string,
	[feetLabel, inchLabel]: readonly [string, string] = ['', ''],
): string {
	let feet = Math.floor(Math.abs(value) / 12);
	let rest = inches(Math.abs(value) - feet * 12);
	if (Number(rest) === 12) {
		feet++;
		rest = inches(0);
	}
	return `${value < 0 ? '-' : ''}${feet}${feetLabel} ${rest}${inchLabel}`;
}

/** A number, in inches or radians, by the FIELDPICTURE codes 0 to 9 and 15 to 18. */
export function numericFieldPicture(
	value: number,
	code: number,
	displayUnit: string | undefined,
	dimension?: VisioFormulaUnit,
): string | undefined {
	if (code < 0 || code > 18 || (code > 9 && code < 15) || !Number.isInteger(code)) return undefined;
	const definition = visioDisplayUnit(displayUnit);
	if (!definition || (dimension && definition[0] !== dimension)) return undefined;
	const general = code < 2;
	const decimals = general ? 4 : Math.floor((code - 2) / 2);
	const displayed = value / definition[1];
	const size = Math.abs(displayed);
	if (!Number.isFinite(displayed)) return undefined;
	if (code >= 15) {
		const fraction = fractionalFieldNumber(displayed, code < 17 ? 9 : 99);
		return fraction === undefined ? undefined : fraction + (code % 2 === 0 ? definition[2] : '');
	}
	// Integer overflow and larger general-number precision remain unverified.
	if ((general || !decimals) && size > 1e15) return undefined;
	const fixed = (number: number, digits: number) =>
		writeVisioNumber(number, digits ? `0.${(general ? '#' : '0').repeat(digits)}` : '0')!;
	const label = code % 2 ? definition[2] : '';
	if (!decimals || !size || (size < 1e15 && size >= 0.5 / 10 ** decimals))
		return fixed(displayed, decimals) + label;
	const [coefficient, power] = displayed.toExponential().split('e');
	let mantissa = fixed(Number(coefficient), size >= 1e15 ? decimals : decimals - 1);
	let exponent = Number(power);
	// Native Visio expands the fixed mantissa precision when rounding carries its exponent.
	if (Math.abs(Number(mantissa)) >= 10) {
		exponent += 1;
		mantissa = fixed(Math.sign(displayed), decimals);
	}
	if (!general && !mantissa.includes('.')) mantissa += '.';
	return mantissa + (code % 2 ? 'e' : 'E') + exponent + label;
}

/** The runs of equal letters in a picture that the date formatter writes as Visio does. */
const DATE_TOKENS = /^(?:yyyy|yy|M{1,4}|d{1,4}|HH?|hh?|mm?|ss?|tt)$/;

/** The runs of equal letters in a date picture, without its quoted text. */
const dateRuns = (body: string): string[] =>
	body.replace(/'[^']*'/g, ' ').match(/([A-Za-z])\1*/g) ?? [];

/** What stands in a `{{...}}` picture; undefined for other letters or parts. */
export function visioDatePicture(picture: string): string | undefined {
	const body = /^\{\{((?:[^{}'"\\]|'[^'{}]*')+)\}\}$/.exec(picture)?.[1]?.replaceAll('am/pm', 'tt');
	const runs = body === undefined ? [] : dateRuns(body);
	return runs.length && runs.every((run) => DATE_TOKENS.test(run)) ? body : undefined;
}

/** Languages whose full names of months and days a browser writes as Visio 16 does. */
const SAME_NAMES = /^(?:(?:af|da|de|es|fi|fr|it|ja|ko|nb|nl|pl|pt|ru|sv|tr)(?:-|$)|zh-CN$)/i;

/**
 * The locale to write the names of a date picture in, for a language of `Char.LangID`; undefined
 * where Visio's names are not known here. Short names and am/pm differ in most languages. A month has
 * its second form next to a day (`5 мая`), in Visio also before it; alone it is capital in Russian.
 */
export function visioDateLocale(body: string, language = ''): string | undefined {
	const runs = dateRuns(body);
	if (!runs.some((run) => /^(?:MMMM?|dddd?|tt)$/.test(run))) return 'en-US';
	// Visio 16 saves the tag (`en-US`), older files and this editor the Windows number (1033).
	const id = Number(language);
	const tag = id ? proofingLanguages.find((item) => item.id === id)?.tag : language;
	if (/^en(?:-|$)/i.test(tag ?? '') || (id & 0x3ff) === 9) return 'en-US';
	if (!tag || !SAME_NAMES.test(tag) || runs.some((run) => /^(?:MMM|ddd|tt)$/.test(run)))
		return undefined;
	const month = runs.indexOf('MMMM');
	const day = runs.findIndex((run) => /^dd?$/.test(run));
	return month >= 0 && (day > month || (day < 0 && /^ru/i.test(tag))) ? undefined : tag;
}

/**
 * A serial day by a date picture, in English or another `locale`. Visio rounds it to the second and
 * shows nothing for days before 30 December 1899 or after 31 December 4095.
 */
export function visioDateText(serial: number, picture: string, locale = 'en-US'): string {
	if (!(serial >= 0 && serial < 802_075)) return '';
	const date = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400) * 1000);
	return formatDatePicture(date, picture, {
		utc: true,
		uppercasePeriod: true,
		monthAfterDay: true,
		locale,
	});
}

/**
 * A number written here in another language than US English: with its decimal and thousands signs,
 * and without the point after a unit, which only US settings have (`mm.` and `mm`).
 */
export function localizeVisioNumber(text: string, locale = 'en-US'): string {
	if (locale === 'en-US') return text;
	const sign = (type: string, options: Intl.NumberFormatOptions) =>
		new Intl.NumberFormat(locale, options)
			.formatToParts(1234567.5)
			.find((part) => part.type === type)?.value ?? '';
	const decimal = sign('decimal', {});
	// Windows separates thousands as amounts of money do, which matters for Austria.
	const group = sign('group', { style: 'currency', currency: 'EUR' });
	return text
		.replace(/(?<=\p{L})\./gu, '')
		.replace(/[.,]/g, (mark) => (mark === '.' ? decimal : group));
}

/** A number with its unit by a picture or a FIELDPICTURE code, in US English. */
function writeNumber(
	cell: { value: string; unit: string | undefined },
	picture: string,
	code: number,
	lengthUnit: string,
	plain: boolean,
): string | undefined {
	let { unit } = cell;
	const [, prefix, digits, decimals = '', space, labelled] =
		/^(?:<,(%|deg|FEET\/INCH)>)?([#0,]+(?:\.(0*#*))?)( *)(u?)$/i.exec(picture) ?? [];
	if (unit === 'DL' || unit === 'DP') unit = lengthUnit;
	if (prefix === '%') unit = 'PER';
	if (prefix === 'deg' || unit === 'DA') unit = 'DEG';
	const internal = Number.parseFloat(cell.value) || 0;
	if (unit === 'BOOL' && (!picture || picture === '@')) return internal ? 'TRUE' : 'FALSE';
	const [, size, label] = visioDisplayUnit(unit) ?? ['', 1, ''];
	const write = (number: number, digits: string) => writeVisioNumber(number, digits) ?? '';
	// `toFixed` writes no more; a longer picture is one that is not known.
	if (digits && decimals.length <= 100) {
		if (prefix && prefix.length > 3)
			return feetAndInches(
				Number(internal.toFixed(decimals.length)),
				(rest) => write(rest, digits),
				labelled ? [`${space}ft`, `${space}in`] : undefined,
			);
		return write(internal / size, digits) + (labelled && label ? space + label.trim() : '');
	}
	if (picture === '@') return write(internal / size, '0.0000') + label;
	if (unit === 'F_I' && code < 10)
		// Feet and inches; a part of no inches is left out.
		return feetAndInches(
			internal,
			(rest) => write(rest, code < 2 ? '0.####' : `0.${'0'.repeat((code >> 1) - 1)}`),
			code % 2 ? [' ft.', ' in.'] : undefined,
		).replace(/ 0(\.0*)?( in\.)?$/, '');
	if (code === 10) return feetAndInches(internal, (rest) => write(rest, '0.###'), ["'", '"']);
	if (code === 11) return `${write(internal, '0.####')} rad.`;
	if (code === 12) return `${write((internal * 180) / Math.PI, '0.##')} deg.`;
	if (code === 13 || code === 14)
		return feetAndInches(
			internal,
			(rest) => fractionalFieldNumber(rest, code < 14 ? 9 : 99) ?? '',
			["'", '"'],
		);
	return (
		numericFieldPicture(internal, code, visioDisplayUnit(unit) ? unit : undefined) ??
		(plain ? write(internal / size, '0.####') : undefined)
	);
}

/** The currency of a region, for the ones that are common; the euro has a list of its own. */
const CURRENCIES: Record<string, string> = {
	...{ US: 'USD', GB: 'GBP', CH: 'CHF', LI: 'CHF', SE: 'SEK', NO: 'NOK', DK: 'DKK', IS: 'ISK' },
	...{ PL: 'PLN', CZ: 'CZK', HU: 'HUF', RO: 'RON', TR: 'TRY', UA: 'UAH', RU: 'RUB', IL: 'ILS' },
	...{ CA: 'CAD', AU: 'AUD', NZ: 'NZD', JP: 'JPY', CN: 'CNY', HK: 'HKD', TW: 'TWD', KR: 'KRW' },
	...{ IN: 'INR', SG: 'SGD', ZA: 'ZAR', BR: 'BRL', MX: 'MXN' },
};
const EURO = 'AT BE BG CY DE EE ES FI FR GR HR IE IT LT LU LV MT NL PT SI SK';

/**
 * An amount of money, whose value names its currency (`2.0000EUR`). Visio writes the currency of the
 * PC with its sign and any other with its code. Here the region of `locale` decides; undefined is a
 * picture without a currency, for which the amount is a plain number.
 */
function writeCurrency(value: string, picture: string, code: number, locale: string) {
	const region = new Intl.Locale(locale).maximize().region ?? '';
	const local = EURO.includes(region) ? 'EUR' : CURRENCIES[region];
	const amount = Number.parseFloat(value) || 0;
	const currency = /[A-Z]{3}$/.exec(value)?.[0] ?? local ?? 'USD';
	const money = new Intl.NumberFormat(locale, { style: 'currency', currency });
	if (code >= 0 || picture === '@') {
		if (currency === local) return money.format(amount).replace(/\s/g, ' ');
		const decimals = money.resolvedOptions().maximumFractionDigits ?? 2;
		const digits = writeVisioNumber(amount, decimals ? `#,##0.${'0'.repeat(decimals)}` : '#,##0')!;
		return `${localizeVisioNumber(digits, locale)} ${currency}`;
	}
	const [, before, front, after, space, label] =
		/^(?:<,\$>(u) ([#0,]+(?:\.0*#*)?)|([#0,]+(?:\.0*#*)?)( *)(u))$/i.exec(picture) ?? [];
	const digits = writeVisioNumber(amount, front ?? after ?? '');
	if (digits === undefined) return undefined;
	const sign =
		currency === local
			? money.formatToParts(amount).find((part) => part.type === 'currency')!.value
			: (before ?? label) === 'u'
				? currency.toLowerCase()
				: currency;
	const number = localizeVisioNumber(digits, locale);
	return before ? `${sign} ${number}` : number + space + sign;
}

export interface VisioValueOptions {
	/** The unit of the page's drawing scale, for lengths in drawing units. Default inches. */
	lengthUnit?: string | undefined;
	/** The language of the reader, such as `navigator.language`. Default US English. */
	locale?: string | undefined;
	/** Show the plain number for a picture that is not known. Default true. */
	plain?: boolean;
}

/**
 * The text Visio shows for a cell's value with a format, as its `Application.FormatResult` does:
 * `1500 mm.` for 59.055 with the unit MM and `0 u`. `picture` is a Format cell's value, where
 * `esc(n)` stands for `FIELDPICTURE(n)`; an empty one writes the value with its unit. Undefined is a
 * date in another style of the PC, and with `plain` off a number picture that is not known here.
 */
export function formatVisioValue(
	cell: { value?: string; unit?: string },
	picture = '',
	{ lengthUnit = 'IN', locale = 'en-US', plain = true }: VisioValueOptions = {},
): string | undefined {
	let saved = cell.value ?? '';
	let unit = cell.unit;
	// The short date of the PC, without the time.
	const short = picture === 'ddddd';
	if (short) picture = 'esc(0)';
	const code = picture ? Number(/^esc\((\d+)\)$/.exec(picture)?.[1] ?? Number.NaN) : 1;
	const date = visioDatePicture(picture);
	if (unit === 'DATE' || date !== undefined || short) {
		let serial = visioIsoDateSerial(saved) ?? (Number.parseFloat(saved) || 0);
		if (short) serial = Math.floor(Math.round(serial * 86_400) / 86_400);
		if (unit === 'STR') return '';
		if (date !== undefined) return visioDateText(serial, date);
		if (!(code < 20)) return undefined;
		const inRange = visioDateText(serial, 'd');
		if (!inRange || locale === 'en-US')
			return visioDateText(serial, serial % 1 ? 'M/d/yyyy h:mm:ss tt' : 'M/d/yyyy');
		return new Intl.DateTimeFormat(locale, {
			timeZone: 'UTC',
			...{ year: 'numeric', month: '2-digit', day: '2-digit' },
			...(serial % 1 ? { hour: '2-digit', minute: '2-digit', second: '2-digit' } : {}),
		})
			.format(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400) * 1000)
			.replace(', ', ' ');
	}
	if (picture.startsWith('{')) return undefined;
	if (unit === 'STR') {
		// A number with or without a unit that is saved as a text is still written as a number.
		const typed = /^(-?\d+(?:[.,]\d+)?) ?(in|mm|cm|m|ft|pt|deg|°|%)?\.?$/.exec(saved);
		const name = typed?.[2] === '%' ? 'PER' : typed?.[2] === '°' ? 'DEG' : typed?.[2];
		if (picture && typed && code > 0 && code < 19 && (name || (code > 1 && code < 10))) {
			unit = name?.toUpperCase();
			saved = String(Number(typed[1]!.replace(',', '.')) * visioDisplayUnit(unit)![1]);
		} else if (picture === '@+') return saved.toUpperCase();
		else if (picture === '@-') return saved.toLowerCase();
		else return code >= 0 || picture.includes('@') ? saved : '';
	}
	if (unit === 'CY' || picture.startsWith('<,$>')) {
		const money = writeCurrency(saved, picture, code, locale);
		if (money !== undefined) return money;
	}
	const text = writeNumber({ value: saved, unit }, picture, code, lengthUnit, plain);
	return text === undefined ? undefined : localizeVisioNumber(text, locale);
}
