/**
 * The measurer for text in a family with no font file: the advance widths measured from the
 * Office fonts (`text/font-metrics`) where the family is one of them, else a formula, and the
 * single line height Word gives an Office font (its Windows metrics and the leading Word adds
 * above them). DOM-free.
 */
import { createFakeMeasurer, type LayoutFontSpec, type TextMeasurer } from '../layout/index';
import { angsanaNewWidthEm } from '../layout/angsana-new';
import {
	designTextWidthEm,
	isEastAsianChar,
	officeAverageCharWidthEm,
	officeFontVerticalMetrics,
} from '../../text/index';
import { OFFICE_FONT_LEADING } from '../../text/font-metrics/office-font-leading.generated';
import {
	namedFontVerticalMetrics,
	type VerticalMetrics,
} from '../../text/font-metrics/vertical-metrics';

/** Word adds 76/256 em of leading, split across the baseline, to these legacy fonts. */
export function wordEastAsianVerticalEm({
	authoredFamily,
	family,
}: LayoutFontSpec): VerticalMetrics | undefined {
	const metrics = namedFontVerticalMetrics(authoredFamily ?? family);
	return metrics
		? { ascent: metrics.ascent + 38 / 256, descent: metrics.descent + 38 / 256 }
		: undefined;
}

/**
 * An Office font's metrics as Word lays a line out on them: a font without a typographic line gap
 * gets the leading its `hhea` gap adds past its Windows ascent and descent above the ascent, as
 * the font-file measurer gives a supplied file (Arial and Times New Roman: 2355/2048 em).
 */
function wordOfficeVerticalEm(family: string): VerticalMetrics | undefined {
	const metrics = officeFontVerticalMetrics(family);
	if (!metrics || metrics.lineGap) return metrics;
	const leading = OFFICE_FONT_LEADING.get(family.trim().toLowerCase()) ?? 0;
	return { ascent: metrics.ascent + leading, descent: metrics.descent };
}

function homoglyphs(letters: string, latin: string): Record<string, string> {
	return Object.fromEntries([...letters].map((letter, index) => [letter, latin[index] ?? '']));
}

/**
 * ASCII characters whose advance is closest to a character outside printable ASCII in Arial,
 * Times New Roman and Calibri: a no-break space takes a space, a single curly quote about a comma,
 * a double one a straight double quote and an en dash a figure; Cyrillic and Greek letters drawn
 * like Latin ones take the Latin letter's.
 */
const STAND_INS: Readonly<Record<string, string>> = {
	'\u00a0': ' ',
	'\u2018': ',',
	'\u2019': ',',
	'\u201a': ',',
	'\u201c': '"',
	'\u201d': '"',
	'\u201e': '"',
	'\u2013': '0',
	...homoglyphs(
		'\u0410\u0412\u0415\u041a\u041c\u041d\u041e\u0420\u0421\u0422\u0425' +
			'\u0430\u0435\u043e\u0440\u0441\u0443\u0445\u0456\u0458\u0455',
		'ABEKMHOPCTXaeopcyxijs',
	),
	...homoglyphs(
		'\u0391\u0392\u0395\u0396\u0397\u0399\u039a\u039c\u039d\u039f\u03a1\u03a4\u03a5\u03a7\u03bf',
		'ABEZHIKMNOPTYXo',
	),
};

/**
 * The measured advance (em) of one character; outside printable ASCII its stand-in's
 * (`STAND_INS`); a Latin letter with combining accents (`é`, `å`, `ș`) advances as its base
 * letter, as the accented letters of the Office fonts do; another Cyrillic letter as an `n`, or
 * an `N` when it is a capital. `undefined` when the family has no measurements or the character
 * no stand-in.
 */
function charWidthEm(char: string, family: string, bold: boolean): number | undefined {
	const measured = designTextWidthEm(char, family, bold);
	if (measured !== undefined) return measured;
	const stand = STAND_INS[char];
	if (stand) return designTextWidthEm(stand, family, bold);
	const parts = char.normalize('NFD');
	const base = parts[0] ?? '';
	if (/^[\u0400-\u04ff]$/u.test(base))
		return designTextWidthEm(base === base.toLowerCase() ? 'n' : 'N', family, bold);
	return /^[A-Za-z]\p{Mn}*$/u.test(parts) ? designTextWidthEm(base, family, bold) : undefined;
}

/**
 * Estimates text in a family with no file. A word with characters the measurements do not cover
 * is measured character by character, so its ASCII letters keep their measured advances; East
 * Asian characters take a full em (half for halfwidth forms) and others the formula's estimate.
 */
export function createEstimatedMeasurer(): TextMeasurer {
	const fake = createFakeMeasurer();
	const vertical = (font: LayoutFontSpec) =>
		wordEastAsianVerticalEm(font) ?? wordOfficeVerticalEm(font.family);
	return {
		widthOf(text, font) {
			const isAngsana = font.family.trim().toLowerCase() === 'angsana new';
			const chars = text.replace(/[\t\n]/g, '');
			const bold = !!font.bold;
			const italic = !!font.italic;
			const em =
				(isAngsana ? angsanaNewWidthEm(chars, bold, italic) : undefined) ??
				designTextWidthEm(chars, font.family, bold);
			if (em !== undefined) return em * font.sizePx;
			let width = 0;
			for (const char of text) {
				if (isEastAsianChar(char)) {
					const codePoint = char.codePointAt(0) ?? 0;
					const halfWidth =
						(codePoint >= 0xff61 && codePoint <= 0xffdc) ||
						(codePoint >= 0xffe8 && codePoint <= 0xffee);
					width += font.sizePx * (halfWidth ? 0.5 : 1);
				} else {
					const known =
						(isAngsana ? angsanaNewWidthEm(char, bold, italic) : undefined) ??
						charWidthEm(char, font.family, bold);
					width += known === undefined ? fake.widthOf(char, font) : known * font.sizePx;
				}
			}
			return width;
		},
		lineHeightOf(font) {
			const metrics = vertical(font);
			return metrics
				? (metrics.ascent + metrics.descent + (metrics.lineGap ?? 0)) * font.sizePx
				: fake.lineHeightOf(font);
		},
		ascentOf(font) {
			const metrics = vertical(font);
			return metrics
				? (metrics.ascent + (metrics.lineGap ?? 0) / 2) * font.sizePx
				: fake.lineHeightOf(font) * 0.8;
		},
		averageCharWidthOf(font) {
			const em = officeAverageCharWidthEm(font.family, font.bold, font.italic);
			return em === undefined ? undefined : em * font.sizePx;
		},
	};
}
