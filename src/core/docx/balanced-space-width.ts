import type { RunFormatting } from './run-style-model';

/**
 * Double-byte fonts Word balances spaces against when the document defaults name one as the East
 * Asian font: their average character is half an em.
 */
const DOUBLE_BYTE_FONTS = new Set([
	'ms mincho',
	'ms pmincho',
	'ms gothic',
	'ms pgothic',
	'ms ui gothic',
	'simsun',
	'nsimsun',
	'宋体',
]);

/** Whether `name` is one of the double-byte fonts above. */
export function isDoubleByteFont(name: string | undefined): boolean {
	return DOUBLE_BYTE_FONTS.has(name?.trim().toLowerCase() ?? '');
}

/**
 * What each space of a run of two or more spaces measures under
 * `w:balanceSingleByteDoubleByteWidth`: `'average'` for the average character width of the
 * space's own font, a number for that many ems, `undefined` when Word leaves spaces alone.
 *
 * Measured in Word 16, at 10 and 12 pt: only the East Asian font of the document defaults
 * decides, for every paragraph (one on a style or a run changes nothing). From the theme
 * (`w:eastAsiaTheme`), whatever its typeface, spaces take the average character width of their
 * own font (Times New Roman 0.40 em, Arial 0.44 em, Calibri 0.52 em). Named, MS Mincho, MS Gothic,
 * SimSun or 宋体 give half an em, whatever the space's font; any other font, or a missing one,
 * leaves spaces alone when the document declares its run defaults. Without a default w:rPr,
 * Word falls back to the theme-style average (#841). A single space always keeps its width.
 */
export function balancedSpaceWidth(
	enabled: boolean | undefined,
	docDefaults: RunFormatting | undefined,
): 'average' | number | undefined {
	if (!enabled) return undefined;
	if (!docDefaults || docDefaults.fontTheme?.eastAsia) return 'average';
	return isDoubleByteFont(docDefaults.fontFamilyEastAsia) ? 0.5 : undefined;
}
