// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Checking a value for a form field against its constraints and writing it as the field shows it:
// a date with the field's date picture, a number with its number picture, a legacy text field's
// text case. A value that does not fit is refused with the reason, never guessed at.
import { formatWordDate } from './field-date';
import { decimalSeparatorForLanguage } from '../text/decimal-tab';
import { fractionPart, integerPart, roundDecimals, shift, toDigits } from '../xlsx/numfmt/decimal';
import { applyFieldTextCase, type FieldTextCase } from './field-instruction';
import type { FormField } from './form-field-model';
import type { FormFieldChoice, FormFieldInfo } from './form-fill-fields';

/** What a host can give a field: text, a check box state, or a number. */
export type FormFieldValue = string | boolean | number;

/** A value made ready for a field, or the reason it cannot go in. */
export type PreparedValue =
	| { text: string; date?: Date }
	| { checked: boolean }
	| { choice: number }
	| { clear: true }
	| { reason: string };

/** A calendar day given as `YYYY-MM-DD` (a time after it is ignored). */
export function parseDay(value: string): Date | undefined {
	const match = /^(\d{4})-(\d{2})-(\d{2})(?:T[\d:.]+(?:Z|[+-]\d{2}:\d{2})?)?$/u.exec(value.trim());
	if (!match) return undefined;
	const [year, month, day] = [Number(match[1]), Number(match[2]), Number(match[3])];
	const date = new Date(year, month - 1, day);
	return date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day
		? date
		: undefined;
}

function commaDecimal(section: string, locale?: string): boolean {
	const point = section.lastIndexOf('.');
	const comma = section.lastIndexOf(',');
	if (point >= 0 && comma >= 0) return comma > point;
	if (comma >= 0 && !/,[#0]{3}(?![#0])/u.test(section)) return true;
	if (point >= 0 && !/\.[#0]{3}(?![#0])/u.test(section)) return false;
	return decimalSeparatorForLanguage(locale) === ',';
}

const swapSeparators = (value: string) =>
	value.replace(/[.,]/gu, (mark) => (mark === ',' ? '.' : ','));

/** Numeric form values, including the grouping, currency and percentage
 * signs in a saved result. Require the entire value to be numeric. */
export function formNumber(text: string, picture = '', locale?: string): number | undefined {
	if (text.length > 128 || picture.length > 512) return undefined;
	const numeric = commaDecimal(picture.split(';', 1)[0]!, locale) ? swapSeparators(text) : text;
	const value = numeric.trim();
	const parens = value.startsWith('(') && value.endsWith(')');
	const match =
		/^([+-]?)([$€£¥]?)(-?)(\d{1,3}(?:,\d{3})+(?:\.\d*)?|\d+(?:\.\d*)?|\.\d+)(%?)$/u.exec(
			parens ? value.slice(1, -1) : value,
		);
	if (!match || (match[1] && match[3]) || (parens && (match[1] || match[3]))) return undefined;
	const raw = match[4]!.replace(/,/g, '');
	if (raw.replace('.', '').replace(/^0+/u, '').length > 15) return undefined;
	const sign = parens || match[1] === '-' || match[3] ? -1 : 1;
	return (sign * Number(raw)) / (match[5] ? 100 : 1);
}

/**
 * A number written with a Word number picture (`0`, `0.00`, `#,##0.00`, `0%`, with text around
 * it, and a second `;` section for negative numbers). Undefined for a picture it cannot read.
 */
export function formatNumber(value: number, picture: string, locale?: string): string | undefined {
	if (!Number.isFinite(value) || picture.length > 512) return undefined;
	const [positive, negative, zero, extra] = picture.split(';');
	if (extra !== undefined) return undefined;
	const own = value < 0 && negative !== undefined;
	const section = value === 0 && zero !== undefined ? zero : own ? negative : positive!;
	if (value === 0 && section === zero && /^(['"])[^'"]*\1$/u.test(section))
		return section.slice(1, -1);
	const comma = commaDecimal(section, locale);
	const match = /^([^#0,.%]*)([#0,]+)(?:\.(0*#*))?(%?)([^#0,.%]*)$/u.exec(
		comma ? swapSeparators(section) : section,
	);
	if (!match || match[3] === '' || !/^[#0]+(?:,[#0]{3})*$/u.test(match[2]!)) return undefined;
	const [, prefix = '', whole = '', fraction = '', percent = '', suffix = ''] = match;
	if (['[', ']', '\\'].some((char) => (prefix + suffix).includes(char)) || fraction.length > 100)
		return undefined;
	const rounded = roundDecimals(shift(toDigits(value), percent ? 2 : 0), fraction.length);
	const required = fraction.match(/0/gu)?.length ?? 0;
	const decimals = fractionPart(rounded, fraction.length).replace(/0+$/u, '').padEnd(required, '0');
	let integer = (integerPart(rounded) || '0').padStart(whole.match(/0/gu)?.length ?? 0, '0');
	if (whole.includes(',')) integer = integer.replace(/\B(?=(\d{3})+(?!\d))/gu, ',');
	const amount = decimals ? `${integer}.${decimals}` : integer;
	const literal = (s: string) => s.replace(/'([^']*)'|"([^"]*)"/gu, '$1$2');
	const sign = value < 0 && !own ? '-' : '';
	return (
		literal(prefix) + sign + (comma ? swapSeparators(amount) : amount) + percent + literal(suffix)
	);
}

/** Word's text formats for a legacy text field (`w:textInput/w:format`). */
const TEXT_CASES: Record<string, FieldTextCase> = {
	UPPERCASE: 'upper',
	LOWERCASE: 'lower',
	'FIRST CAPITAL': 'firstcap',
	'TITLE CASE': 'caps',
};

function textWithCase(text: string, format: string) {
	const mode = Object.hasOwn(TEXT_CASES, format) ? TEXT_CASES[format] : undefined;
	return mode ? applyFieldTextCase(text, mode) : text;
}

/** An ISO date or a numeric day matching the order of the field's picture.
 * Never let Date.parse guess between day-first and month-first input. */
function typedDay(text: string, order: string) {
	const iso = !text.includes('T') && parseDay(text);
	if (iso) return iso;
	const match = /^(\d{1,4})([./-])(\d{1,2})\2(\d{1,4})$/u.exec(text.trim());
	if (!match) return undefined;
	const parts = [match[1]!, match[3]!, match[4]!];
	const year = parts[order.indexOf('y')]!;
	const month = parts[order.indexOf('M')]!;
	const day = parts[order.indexOf('d')]!;
	if (year.length !== 4 || month.length > 2 || day.length > 2) return undefined;
	return parseDay(`${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`);
}

/** Format a locally edited text result as the caret leaves it. Invalid or
 * unsupported pictures and values leave the original input editable. */
export function formatTypedFormText(
	input: NonNullable<FormField['textInput']>,
	text: string,
	locale?: string,
): string | undefined {
	const picture = input.format;
	if (!picture || picture.length > 512 || !text.trim()) return undefined;
	let shown: string | undefined;
	if (input.type === 'number') {
		for (const symbol of ['$', '€', '£', '¥', '%'])
			if (text.includes(symbol) && !picture.includes(symbol)) return undefined;
		const amount = formNumber(text, picture, locale);
		if (amount !== undefined) shown = formatNumber(amount, picture, locale);
	} else if (input.type === 'date') {
		const tokens = picture.replace(/'[^']*'|"[^"]*"|d{3,4}|E{3,4}/gu, '');
		if (/[A-Za-z]/u.test(tokens.replace(/yyyy|yy|M{1,4}|dd?/gu, ''))) return undefined;
		const order = tokens
			.match(/yyyy|yy|M{1,4}|dd?/gu)
			?.map((part) => part[0])
			.join('');
		if (order !== 'Mdy' && order !== 'dMy' && order !== 'yMd') return undefined;
		const date = typedDay(text, order);
		if (date) shown = formatWordDate(date, picture, locale);
	} else if (!input.type || input.type === 'regular') {
		shown = textWithCase(text, picture);
	}
	if (!shown || shown === text || (input.maxLength && shown.length > input.maxLength))
		return undefined;
	return shown;
}

/** The entry a value names: by its text or value, then the same ignoring case when only one does. */
export function choiceIndex(
	choices: readonly FormFieldChoice[],
	value: string,
): number | undefined {
	const exact = choices.findIndex((item) => item.display === value || item.value === value);
	if (exact >= 0) return exact;
	const folded = value.toLocaleLowerCase();
	const near = choices
		.map((item, index) => ({ item, index }))
		.filter(
			({ item }) =>
				item.display.toLocaleLowerCase() === folded || item.value.toLocaleLowerCase() === folded,
		);
	return near.length === 1 ? near[0]!.index : undefined;
}

const entriesOf = (choices: readonly FormFieldChoice[]) =>
	choices.map((item) => item.display).join(', ');

/** A legacy text field takes no more characters than its maximum length, whatever its type. */
function fits(field: FormFieldInfo, prepared: PreparedValue): PreparedValue {
	if (!('text' in prepared) || !field.maxLength || [...prepared.text].length <= field.maxLength)
		return prepared;
	return { reason: `longer than the field's ${field.maxLength} characters` };
}

/** Checks `value` for `field` and turns it into what the field will hold. */
export const prepareValue = (field: FormFieldInfo, value: FormFieldValue): PreparedValue =>
	fits(field, prepare(field, value));

function prepare(field: FormFieldInfo, value: FormFieldValue): PreparedValue {
	if (field.type === 'checkbox')
		return typeof value === 'boolean' ? { checked: value } : { reason: 'expected true or false' };
	if (typeof value === 'boolean') return { reason: 'expected text, not true or false' };
	const text = typeof value === 'number' ? String(value) : value;
	if (text === '') {
		if (field.source === 'legacy' && field.type === 'dropdown')
			return { reason: 'a drop-down form field always shows one of its entries' };
		return { clear: true };
	}
	if (field.type === 'dropdown') {
		const index = choiceIndex(field.choices ?? [], text);
		if (index !== undefined) return { choice: index };
		return field.allowsOtherText
			? { text }
			: { reason: `not one of the entries: ${entriesOf(field.choices ?? [])}` };
	}
	if (field.type === 'date') {
		const date = parseDay(text);
		if (!date) return { reason: 'expected a date as YYYY-MM-DD' };
		// A control writes its own date text; a legacy field shows the date with its picture.
		const shown =
			field.source === 'control'
				? ''
				: formatWordDate(date, field.format ?? 'M/d/yyyy', field.locale ?? 'en-US');
		return { text: shown, date };
	}
	if (field.type === 'number') {
		if (typeof value !== 'number' && !/^[-+]?(\d+(?:\.\d*)?|\.\d+)$/u.test(text.trim()))
			return { reason: 'expected a number' };
		const amount = Number(text);
		if (!Number.isFinite(amount)) return { reason: 'expected a finite number' };
		return {
			text: (field.format && formatNumber(amount, field.format, field.locale)) || String(amount),
		};
	}
	if (/[\r\n]/u.test(text) && !field.multiLine) return { reason: 'the field takes one line' };
	// The format is file text; only an own entry of TEXT_CASES is a text case.
	return {
		text: field.source === 'legacy' && field.format ? textWithCase(text, field.format) : text,
	};
}
