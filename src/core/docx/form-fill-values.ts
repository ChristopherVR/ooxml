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
	if (comma >= 0 && !/,[#0xX]{3}(?![#0xX])/u.test(section)) return true;
	if (point >= 0 && !/\.[#0xX]{3}(?![#0xX])/u.test(section)) return false;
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
		/^([+-]?)([$€£¥]?)([ +-]?)(\d{1,3}(?:,\d{3})+(?:\.\d*)?|\d+(?:\.\d*)?|\.\d+)(%?)$/u.exec(
			parens ? value.slice(1, -1) : value,
		);
	// A picture's `-` writes a space for a positive number, which can stand after its currency.
	const inner = match?.[3]?.trim();
	if (!match || (match[1] && inner) || (parens && (match[1] || inner))) return undefined;
	const raw = match[4]!.replace(/,/g, '');
	if (raw.replace('.', '').replace(/^0+/u, '').length > 15) return undefined;
	const sign = parens || match[1] === '-' || inner === '-' ? -1 : 1;
	return (sign * Number(raw)) / (match[5] ? 100 : 1);
}

const QUOTED = /'([^']*)'|"([^"]*)"/gu;
/** An `x` in a word (`Tax 0.00`) and not beside a place of the number. */
const WORD_X = /(?<=[a-wyz])x(?![#0.,x])|(?<![#0.,x])x(?=[a-wyz])/giu;
const HIDDEN = 0xe000;
const hide = (text: string) =>
	text.replace(/[xX+-]/gu, (mark) => String.fromCharCode(mark.charCodeAt(0) + HIDDEN));
/** Moves the `x`, `+` and `-` of text out of the way of those that mean something. */
const hideText = (section: string) => section.replace(QUOTED, hide).replace(WORD_X, hide);

/** The text around a picture's number, with its sign where the picture has `+` or `-`. */
const literalText = (text: string, value: number) =>
	text
		.replace(/[+-]/gu, (mark) => (value < 0 ? '-' : value > 0 && mark === '+' ? '+' : ' '))
		.replace(QUOTED, '$1$2')
		.replace(/[\ue02b\ue02d\ue058\ue078]/gu, (mark) =>
			String.fromCharCode(mark.charCodeAt(0) - HIDDEN),
		);

/**
 * A number written with a Word number picture (ECMA-376 Part 1, 17.16.4.2): `0`, `0.00`,
 * `#,##0.00`, `0%`, with text around it, `+` or `-` where the sign goes, and sections after `;`
 * for negative numbers and zero. An `x` drops the digits to its left, or after the decimal point
 * rounds to its place. Undefined for a picture it cannot read.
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
	const match = /^([^#0,.%xX]*)([#0,.xX]+)(%?)([^#0,.%xX]*)$/u.exec(
		hideText(comma ? swapSeparators(section) : section),
	);
	if (!match) return undefined;
	const [, prefix = '', places = '', percent = '', suffix = ''] = match;
	const [whole = '', fraction, more] = places.split('.');
	if (more !== undefined || (whole ? !/^[#0xX]+(?:,[#0xX]{3})*$/u.test(whole) : !fraction))
		return undefined;
	if (fraction !== undefined && !/^(?:0+#*|#+|0*[xX])$/u.test(fraction)) return undefined;
	const scale = fraction?.length ?? 0;
	if (['[', ']', '\\'].some((char) => (prefix + suffix).includes(char)) || scale > 100)
		return undefined;
	const rounded = roundDecimals(shift(toDigits(value), percent ? 2 : 0), scale);
	const required = fraction?.match(/[0xX]/gu)?.length ?? 0;
	const decimals = fractionPart(rounded, scale).replace(/0+$/u, '').padEnd(required, '0');
	// `.00` names no place before the point, so none is filled there.
	let integer = integerPart(rounded) || (whole ? '0' : '');
	const dropped = whole.search(/[xX]/u);
	if (dropped >= 0) integer = integer.slice(-whole.slice(dropped).replace(/,/gu, '').length);
	integer = integer.padStart(whole.match(/0/gu)?.length ?? 0, '0');
	if (whole.includes(',')) integer = integer.replace(/\B(?=(\d{3})+(?!\d))/gu, ',');
	const amount = decimals ? `${integer}.${decimals}` : integer;
	// `.#` has no place for a zero: nothing would be left of the number.
	if (!amount) return undefined;
	const sign = value < 0 && !own && !/[+-]/u.test(prefix + suffix) ? '-' : '';
	return (
		literalText(prefix, value) +
		sign +
		(comma ? swapSeparators(amount) : amount) +
		percent +
		literalText(suffix, value)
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
	if (order.length !== 3) return undefined;
	const parts = [match[1]!, match[3]!, match[4]!];
	const year = parts[order.indexOf('y')]!;
	const month = parts[order.indexOf('M')]!;
	const day = parts[order.indexOf('d')]!;
	if (year.length !== 4 || month.length > 2 || day.length > 2) return undefined;
	return parseDay(`${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`);
}

/** A typed time of day as hours, minutes and seconds. */
function typedTime(text: string): [number, number, number] | undefined {
	const match = /^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([ap])\.?m\.?)?$/iu.exec(text);
	if (!match) return undefined;
	const half = match[4]?.toLowerCase();
	let hour = Number(match[1]);
	const [minute, second] = [Number(match[2]), Number(match[3] ?? 0)];
	if (minute > 59 || second > 59 || (half ? hour < 1 || hour > 12 : hour > 23)) return undefined;
	if (half) hour = (hour % 12) + (half === 'p' ? 12 : 0);
	return [hour, minute, second];
}

/** A typed date, time, or both, whichever `picture` shows. A part that the picture has and the
 * text lacks, or the reverse, leaves the text as it was typed. */
function typedMoment(text: string, picture: string): Date | undefined {
	if (text.length > 128) return undefined;
	const tokens = picture.replace(/'[^']*'|"[^"]*"|d{3,4}|E{3,4}/gu, '');
	const known = /yyyy|yy|M{1,4}|dd?|HH?|hh?|mm?|ss?|am\/pm|AM\/PM/gu;
	if (/[A-Za-z]/u.test(tokens.replace(known, ''))) return undefined;
	const parts = tokens.match(known) ?? [];
	const order = parts.filter((part) => /^[yMd]/u.test(part)).map((part) => part[0]);
	const clock = parts.some((part) => /^[Hh]/u.test(part));
	if (order.length && !['Mdy', 'dMy', 'yMd'].includes(order.join(''))) return undefined;
	const typed = text.trim();
	const at = typed.search(/(?<!\S)\d{1,2}:/u);
	const timeText = at < 0 ? '' : typed.slice(at);
	const dayText = (at < 0 ? typed : typed.slice(0, at)).trimEnd();
	if (Boolean(dayText) !== order.length > 0 || Boolean(timeText) !== clock) return undefined;
	const date = order.length ? typedDay(dayText, order.join('')) : new Date(2000, 0, 1);
	const time = clock ? typedTime(timeText) : [0, 0, 0];
	if (!date || !time) return undefined;
	const shows = (letter: string) => parts.some((part) => part[0] === letter);
	if ((time[1] && !shows('m')) || (time[2] && !shows('s'))) return undefined;
	date.setHours(time[0]!, time[1], time[2]);
	return date;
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
		const date = typedMoment(text, picture);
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
