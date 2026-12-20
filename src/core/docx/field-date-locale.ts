// What Word 16 shows for the language of a date field's result run: its morning and afternoon
// designators and the pictures DATE and TIME use without a `\@` switch.
//
// Every entry was measured from Word 16's own field results (Windows, December 2026): a document
// whose DATE, TIME, CREATEDATE and SAVEDATE fields carry `w:lang/@w:val`, updated through Word's
// documented automation, its results read back. The Chinese, Japanese, Korean and Arabic
// designators also match the CLDR abbreviated `dayPeriods` format data
// (https://cldr.unicode.org, `main/<language>.xml`). A language Word was not measured in keeps the
// English defaults.

/** Measured designators by language tag (lower case); a bare language covers all its regions. */
const DAY_PERIODS: Readonly<Record<string, readonly [string, string]>> = {
	en: ['AM', 'PM'],
	// German shows none in Germany, but Austria and Switzerland show AM and PM.
	'de-de': ['', ''],
	'de-at': ['AM', 'PM'],
	'de-ch': ['AM', 'PM'],
	'es-es': ['', ''],
	'es-mx': ['a. m.', 'p. m.'],
	'es-us': ['AM', 'PM'],
	fr: ['', ''],
	nl: ['', ''],
	it: ['', ''],
	pt: ['', ''],
	ru: ['', ''],
	sv: ['', ''],
	uk: ['', ''],
	pl: ['AM', 'PM'],
	zh: ['\u4e0a\u5348', '\u4e0b\u5348'],
	ja: ['\u5348\u524d', '\u5348\u5f8c'],
	ko: ['\uc624\uc804', '\uc624\ud6c4'],
	ar: ['\u0635', '\u0645'],
	he: ['\u05dc\u05e4\u05e0\u05d4"\u05e6', '\u05d0\u05d7\u05d4"\u05e6'],
	tr: ['\u00d6\u00d6', '\u00d6S'],
	cs: ['dop.', 'odp.'],
	el: ['\u03c0\u03bc', '\u03bc\u03bc'],
	vi: ['SA', 'CH'],
};

/**
 * DATE without a picture. Word shows the user's own short date for the language of the user's
 * locale (`M/d/yyyy` stands in for it, see `ClockFieldDefaults`) and its own default for every
 * other language. With today's date (two-digit day and month) DATE cannot tell `d` from `dd`, so
 * the padding is the date part SAVEDATE shows without a picture for the same language, which
 * agrees with every DATE result measured.
 */
const DEFAULT_DATES: Readonly<Record<string, string>> = {
	'en-gb': 'dd/MM/yyyy',
	'en-au': 'd/MM/yyyy',
	'en-ca': 'yyyy-MM-dd',
	de: 'dd.MM.yyyy',
	'es-es': 'dd/MM/yyyy',
	'es-mx': 'dd/MM/yyyy',
	'es-us': 'M/d/yyyy',
	'fr-fr': 'dd/MM/yyyy',
	'fr-ca': 'yyyy-MM-dd',
	'fr-be': 'dd-MM-yy',
	'nl-nl': 'd-M-yyyy',
	'nl-be': 'd/MM/yyyy',
	it: 'dd/MM/yyyy',
	pt: 'dd/MM/yyyy',
	ru: 'dd.MM.yyyy',
	'zh-cn': 'yyyy/M/d',
	'zh-tw': 'yyyy/M/d',
	'zh-hk': 'd/M/yyyy',
	ja: 'yyyy/MM/dd',
	ko: 'yyyy-MM-dd',
	ar: 'dd/MM/yyyy',
	he: 'dd/MM/yyyy',
	pl: 'd.MM.yyyy',
	tr: 'd.MM.yyyy',
	sv: 'yyyy-MM-dd',
	cs: 'dd.MM.yyyy',
	uk: 'dd.MM.yyyy',
	el: 'd/M/yyyy',
	vi: 'dd/MM/yyyy',
};

interface ClockFormat {
	picture: string;
	periods?: readonly [string, string];
}

/** Exceptions to TIME's usual `h:mm am/pm` with the field language's designators. */
const DEFAULT_TIMES: Readonly<Record<string, ClockFormat>> = {
	sv: { picture: 'h.mm am/pm' },
	ja: { picture: 'am/pmh\u6642m\u5206' },
	ko: { picture: 'am/pm h\uc2dc m\ubd84' },
	'zh-cn': { picture: 'H时m分' },
	'zh-sg': { picture: 'H时m分' },
	// Only the implicit picture uses English. An explicit AM/PM still shows 上午 or 下午.
	'zh-tw': { picture: 'h:mm am/pm', periods: DAY_PERIODS.en! },
	// Word 16 actually shows the long date for a bare TIME in these regions.
	'zh-hk': { picture: 'yyyy年M月d日dddd' },
	'zh-mo': { picture: 'yyyy年M月d日dddd' },
};

function byLanguage<T>(table: Readonly<Record<string, T>>, locale: string): T | undefined {
	const tag = locale.toLowerCase().replace('_', '-');
	if (Object.hasOwn(table, tag)) return table[tag];
	const language = tag.split('-')[0]!;
	return Object.hasOwn(table, language) ? table[language] : undefined;
}

/** The designators Word 16 shows for `locale`'s `am/pm` pictures; English AM and PM by default. */
export const wordDayPeriods = (locale: string): readonly [string, string] =>
	byLanguage(DAY_PERIODS, locale) ?? DAY_PERIODS.en!;

/** What Word 16 uses for DATE or TIME without `\@` in a result run of `locale`. */
export const wordDefaultClockFormat = (name: 'DATE' | 'TIME', locale: string): ClockFormat =>
	name === 'DATE'
		? { picture: byLanguage(DEFAULT_DATES, locale) ?? 'M/d/yyyy' }
		: (byLanguage(DEFAULT_TIMES, locale) ?? { picture: 'h:mm am/pm' });
