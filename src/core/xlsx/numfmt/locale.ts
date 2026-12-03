// What Excel takes from the machine's regional settings when it shows a number format: the
// digit group and decimal separators of `#,##0.00`, the short date of built-in format 14 and the
// month and weekday names of `mmm`, `mmmm`, `ddd` and `dddd`. These are derived from `Intl`
// (CLDR) for any BCP 47 tag, so they can differ from a Windows locale in small ways (CLDR
// abbreviates German months as `Dez.` where Windows writes `Dez`).

/** The regional settings a number format reads. Resolve one with {@link numberFormatLocale}. */
export interface NumberFormatLocale {
	/** The BCP 47 tag the settings were resolved from. */
	tag: string;
	/** Decimal separator (`.` in en-US, `,` in de-DE). */
	decimal: string;
	/** Digit group separator (`,` in en-US, `.` in de-DE). */
	group: string;
	/** The short date as a format code (`m/d/yyyy` in en-US, `dd"."mm"."yyyy` in de-DE). */
	shortDate: string;
	/** Month names, January first. */
	months: readonly string[];
	/** Abbreviated month names (`mmm`), January first. */
	monthsShort: readonly string[];
	/** Weekday names, Sunday first. */
	days: readonly string[];
	/** Abbreviated weekday names (`ddd`), Sunday first. */
	daysShort: readonly string[];
}

const cache = new Map<string, NumberFormatLocale | undefined>();

/** A literal of a date format code, quoted unless it is a separator the format reads as-is. */
const literal = (text: string): string =>
	/^[/\- ]*$/.test(text) ? text : `"${text.replaceAll('"', '')}"`;

function shortDatePattern(tag: string): string {
	const format = new Intl.DateTimeFormat(tag, {
		dateStyle: 'short',
		timeZone: 'UTC',
		calendar: 'gregory',
		numberingSystem: 'latn',
	});
	// February 3rd shows whether the day and month are padded to two digits.
	let code = '';
	for (const part of format.formatToParts(Date.UTC(2026, 1, 3))) {
		if (part.type === 'year') code += 'yyyy';
		else if (part.type === 'month')
			code += /^\d+$/.test(part.value) ? 'm'.repeat(part.value.length) : 'mmm';
		else if (part.type === 'day') code += part.value.length > 1 ? 'dd' : 'd';
		else if (part.type === 'literal') code += literal(part.value);
	}
	return code;
}

function names(
	tag: string,
	key: 'month' | 'weekday',
	width: 'long' | 'short',
	count: number,
	at: (index: number) => number,
): string[] {
	const format = new Intl.DateTimeFormat(tag, {
		[key]: width,
		timeZone: 'UTC',
		calendar: 'gregory',
	});
	return Array.from({ length: count }, (_, index) => format.format(at(index)));
}

function resolve(tag: string): NumberFormatLocale {
	const parts = new Intl.NumberFormat(tag, { numberingSystem: 'latn' }).formatToParts(1234567.5);
	const decimal = parts.find((part) => part.type === 'decimal')?.value ?? '.';
	const group = parts.find((part) => part.type === 'group')?.value ?? (decimal === ',' ? '.' : ',');
	// 2026-02-01 is a Sunday.
	const month = (index: number) => Date.UTC(2026, index, 1);
	const day = (index: number) => Date.UTC(2026, 1, 1 + index);
	return {
		tag,
		decimal,
		group,
		shortDate: shortDatePattern(tag),
		months: names(tag, 'month', 'long', 12, month),
		monthsShort: names(tag, 'month', 'short', 12, month),
		days: names(tag, 'weekday', 'long', 7, day),
		daysShort: names(tag, 'weekday', 'short', 7, day),
	};
}

/**
 * The separators, short date and names Excel would take from a machine set to `tag` (any BCP 47
 * tag). `undefined` for a tag `Intl` does not accept, so a caller keeps the en-US defaults.
 */
export function numberFormatLocale(tag: string): NumberFormatLocale | undefined {
	if (cache.has(tag)) return cache.get(tag);
	let resolved: NumberFormatLocale | undefined;
	try {
		resolved = resolve(tag);
	} catch {
		resolved = undefined;
	}
	cache.set(tag, resolved);
	return resolved;
}

/** Built-in formats (ids 14 and 22) that show the locale's short date instead of their code. */
export function localizedBuiltin(format: string, locale: NumberFormatLocale): string {
	if (format === 'm/d/yyyy') return locale.shortDate;
	if (format === 'm/d/yyyy h:mm') return `${locale.shortDate} h:mm`;
	return format;
}
