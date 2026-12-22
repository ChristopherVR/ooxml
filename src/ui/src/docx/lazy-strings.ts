// Strings of a dialog that loads on first open: its module adds them to the display locales, so an
// editor that never opens the dialog does not download them. Each row is English, French, German,
// Spanish, Simplified Chinese, Japanese and Korean, and English is the key.
import { EDITOR_LOCALES } from './localization';
import { strings } from './localization-strings';

export type StringRow = readonly [
	en: string,
	fr: string,
	de: string,
	es: string,
	zh: string,
	ja: string,
	ko: string,
];

export function addLazyStrings(rows: readonly StringRow[]): void {
	for (const row of rows)
		EDITOR_LOCALES.forEach((locale, index) => {
			const table = strings[locale] as Record<string, string>;
			// The locales are listed in menu order: en, fr, de, es, zh-CN, ja, ko.
			table[row[0]] = row[index]!;
		});
}
