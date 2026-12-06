// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// List numbers as Word 16 draws a level's number (its list strings, Range.ListFormat.ListString).
// The Western formats are here; the other ST_NumberFormat values and the MS-DOCX custom sequences
// load on demand (`numbering-word-formats.ts`), before a document that uses them is drawn.
import type { NumberingCatalog, NumberingLevelDefinition } from './numbering-model';
import { romanNumeral } from './numbering-numerals';
import { cardinalWords, ordinalNumeral, ordinalWords } from './numbering-text';

type Formatter = (numFmt: string, value: number, customFormat?: string) => string | undefined;

/** Word keeps a numeral-system counter below 32,768: larger values continue from `value mod 32767`. */
export const wrappedListValue = (value: number): number => (value > 32767 ? value % 32767 : value);

/** Word's list Roman numerals: thousands as repeated M, values wrap past 32,767. */
function listRoman(value: number): string {
	const n = wrappedListValue(value);
	if (n <= 0) return ' ';
	const rest = n % 1000;
	return 'M'.repeat(Math.floor(n / 1000)) + (rest ? romanNumeral(rest) : '');
}

/** A, B, ..., Z, AA, ...: one letter repeated per pass through the alphabet, wrapping after 780. */
function latinLetter(value: number): string {
	if (value <= 0) return ' ';
	const n = ((value - 1) % 780) + 1;
	return String.fromCharCode(65 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
}

/** English words, capitalised, for 0 to 999,999; Word draws nothing outside that range. */
function englishWords(value: number, words: (value: number) => string): string {
	if (!Number.isSafeInteger(value) || value < 0 || value > 999_999) return '';
	const text = words(value);
	return text.charAt(0).toUpperCase() + text.slice(1);
}

/** Zero-padded decimal sequences of MS-DOCX 2.4: `001, 002, 003, ...` pads to three digits. */
export const PADDED_CUSTOM_FORMATS: ReadonlyMap<string, number> = new Map([
	['001, 002, 003, ...', 3],
	['0001, 0002, 0003, ...', 4],
	['00001, 00002, 00003, ...', 5],
]);

/** The label of a Western format or of a padded custom format, else undefined. */
function westernListNumber(
	numFmt: string,
	value: number,
	customFormat?: string,
): string | undefined {
	switch (numFmt) {
		case 'decimal':
			return String(value);
		case 'decimalZero':
			return value < 10 && value >= 0 ? `0${value}` : String(value);
		case 'hex':
			// Native Word emits uppercase hexadecimal only within the unsigned 16-bit range.
			return Number.isInteger(value) && value >= 0 && value <= 65535
				? value.toString(16).toUpperCase()
				: '';
		case 'upperRoman':
			return listRoman(value);
		case 'lowerRoman':
			return listRoman(value).toLowerCase();
		case 'upperLetter':
			return latinLetter(value);
		case 'lowerLetter':
			return latinLetter(value).toLowerCase();
		case 'ordinal':
			return ordinalNumeral(value);
		case 'cardinalText':
			return englishWords(value, cardinalWords);
		case 'ordinalText':
			return englishWords(value, ordinalWords);
		case 'none':
		case 'bullet':
			return '';
		case 'custom': {
			// A custom level without its format string draws its decimal fallback.
			if (customFormat === undefined) return String(value);
			if (customFormat === '') return '';
			const width = PADDED_CUSTOM_FORMATS.get(customFormat);
			if (width === undefined) return undefined;
			return value < 0 ? String(value) : String(value).padStart(width, '0');
		}
		default:
			return undefined;
	}
}

/**
 * The loaded formatter. Several bundles of the package (the docx entry, mail merge, layout) each
 * carry a copy of this module, so the formatter is kept in one place they share.
 */
interface LoadedFormats {
	extended?: Formatter;
	loading?: Promise<void>;
}
const loaded: LoadedFormats = ((globalThis as Record<symbol, LoadedFormats | undefined>)[
	Symbol.for('ooxml-core.docx.list-number-formats')
] ??= {});

/** Loads the formats beyond the Western ones; resolves once `formatListNumber` draws them. */
export function loadListNumberFormats(): Promise<void> {
	loaded.loading ??= import('#list-number-formats').then((module) => {
		loaded.extended = module.extendedListNumber;
	});
	return loaded.loading;
}

const needsExtended = (level: NumberingLevelDefinition | undefined): boolean =>
	level !== undefined && westernListNumber(level.numFmt, 1, level.numFmtFormat) === undefined;

/**
 * Loads the extended formats when a level of `catalog` uses one; undefined when nothing needs
 * loading. Call it before drawing a document whose catalog did not come from `loadDocx`.
 */
export function prepareListNumberFormats(
	catalog: NumberingCatalog | undefined,
): Promise<void> | undefined {
	if (loaded.extended || !catalog) return undefined;
	const used =
		Object.values(catalog.abstractNums).some((abstract) =>
			Object.values(abstract.levels).some(needsExtended),
		) ||
		Object.values(catalog.nums).some((num) =>
			Object.values(num.levelOverrides ?? {}).some((override) => needsExtended(override.lvl)),
		);
	return used ? loadListNumberFormats() : undefined;
}

/**
 * The label of `value` in list number format `numFmt`, as Word draws a list level's number.
 * `customFormat` is the `w:format` string of a `custom` level. A format whose formatter has not
 * been loaded (`prepareListNumberFormats`), and an unknown format, draw decimal numbers.
 */
export function formatListNumber(numFmt: string, value: number, customFormat?: string): string {
	return (
		westernListNumber(numFmt, value, customFormat) ??
		loaded.extended?.(numFmt, value, customFormat) ??
		String(value)
	);
}
