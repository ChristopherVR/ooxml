// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { formatDatePicture, type DatePictureOptions } from '../text/date-picture';
import { wordDayPeriods, wordDefaultClockFormat } from './field-date-locale';

// Word date/time field results: the `\@` date-time picture switch (e.g. `\@ "MMMM d, yyyy"`).

/** The `\@` picture of a field instruction, if any (quotes optional). */
export function datePicture(instr: string): string | undefined {
	const match = /\\@\s*(?:"([^"]*)"|(\S+))/.exec(instr);
	return match ? (match[1] ?? match[2]) : undefined;
}

/**
 * Formats `date` with a Word date-time picture. Month and day names follow `locale`; text in
 * quotes is literal. Unrecognized characters are copied as-is, as Word does.
 */
export function formatWordDate(date: Date, picture: string, locale = 'en-US'): string {
	return formatDatePicture(date, picture, { locale });
}

/**
 * How a Word field's `\@` picture reads in the language of its result run: names and morning and
 * afternoon designators in that language, a month after a day number in its contextual form, and
 * `tt` literal (Word 16 shows it as it is).
 */
export const wordFieldDateOptions = (locale: string): DatePictureOptions => ({
	locale,
	monthAfterDay: true,
	periods: wordDayPeriods(locale),
	literalTt: true,
	wordShortDayPeriod: true,
});

/**
 * The machine's date and time formats, which Word uses for a DATE or TIME field without a `\@`
 * picture in the language of the user's locale. Both are Word pictures (`dd/MM/yyyy`,
 * `HH:mm`, `h:mm AM/PM`; Windows' `tt` is written `AM/PM`). A field in another language, or
 * without these, takes Word 16's default for its language (`M/d/yyyy` and `h:mm am/pm` in
 * English).
 */
export interface ClockFieldDefaults {
	/** Word's DATE picture for the language below. */
	date?: string;
	/** Word's TIME picture for the language below. */
	time?: string;
	/**
	 * The language of the user's locale (`en-US`), whose fields take these pictures: a field in
	 * that language or a region of it (`en` matches `en-GB`). Every field when omitted.
	 */
	language?: string;
}

function hostPicture(
	name: 'DATE' | 'TIME',
	locale: string,
	defaults: ClockFieldDefaults | undefined,
): string | undefined {
	const picture = name === 'DATE' ? defaults?.date : defaults?.time;
	if (!picture) return undefined;
	const language = defaults?.language?.toLowerCase();
	if (!language) return picture;
	const tag = locale.toLowerCase();
	return tag === language || tag.startsWith(`${language}-`) ? picture : undefined;
}

/** DATE and TIME results as Word shows them when it updates the field (default pictures included). */
export function dateFieldResult(
	name: 'DATE' | 'TIME',
	instr: string,
	now: Date,
	locale = 'en-US',
	defaults?: ClockFieldDefaults,
): string {
	const picture = datePicture(instr) ?? hostPicture(name, locale, defaults);
	const options = wordFieldDateOptions(locale);
	if (picture !== undefined) return formatDatePicture(now, picture, options);
	const format = wordDefaultClockFormat(name, locale);
	if (format.periods) options.periods = format.periods;
	return formatDatePicture(now, format.picture, options);
}
