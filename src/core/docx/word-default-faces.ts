/**
 * What Word draws a font with when it neither has nor knows it: shared by the PDF export, which
 * picks the face's file, and the layout's font stacks, which measure the text with that face.
 * DOM-free.
 */
import type { FontFallback } from './font-table';
import {
	hasDirectSubstitution,
	stripFontStyleSuffix,
	METRIC_FONT_SUBSTITUTES,
} from '../text/index';
import { isWordSymbolFont } from '../text/symbol-font-names';
import { wordSymbolSubstitute } from './pdf-export/word-symbol-substitute';

// What Word draws a font it neither has nor knows by name with, whatever its PANOSE or pitch:
// Cambria for a font the font table classes as roman or does not list, Calibri for any other
// class (swiss, modern, script, decorative, auto). The metric clones stand in for both. A font
// only named like a symbol font is no exception: Word 16 draws the text and the private-use codes
// of ZapfDingbats and Monotype Sorts, which it does not have, with these faces (#734). The symbol
// fonts Word has keep their own. A symbol character set (02) takes the symbol font its PANOSE
// selects, or Calibri for a PANOSE that is not a symbol font's (word-symbol-substitute.ts).
const WORD_DEFAULT_SERIF = ['Cambria', 'Caladea'];
const WORD_DEFAULT_SANS = ['Calibri', 'Carlito'];
const key = (family: string) =>
	family
		.trim()
		.replace(/^['"]|['"]$/g, '')
		.toLowerCase();

/** The lower-case names a family lists, and its font table alternate. */
export function familyKeys(family: string, fallback?: FontFallback): string[] {
	const names = family
		.split(',')
		.flatMap((name) => {
			// LibreOffice can save a localized East Asian family and its English alias together.
			return name.includes(';') ? [name, ...name.split(';')] : [name];
		})
		.map(key)
		.filter(Boolean);
	const alternate = fallback?.alternate && key(fallback.alternate);
	return alternate ? [...names, alternate] : names;
}

/** Whether Word has or knows a font by `name`, so it never takes the default faces. */
export const knownToWord = (name: string) =>
	Object.hasOwn(METRIC_FONT_SUBSTITUTES, name) ||
	hasDirectSubstitution(name) ||
	hasDirectSubstitution(stripFontStyleSuffix(name) ?? name) ||
	isWordSymbolFont(name);

/** The symbol font Word draws a symbol font it lacks with (#734), else `undefined`. */
export const wordSymbolFace = (names: readonly string[], fallback?: FontFallback) =>
	fallback?.symbol && !names.some(knownToWord)
		? wordSymbolSubstitute(fallback.panose, fallback.familyClass)
		: undefined;

/** Word's default faces for a font it neither has nor knows (`names`), else `undefined`. */
export function wordDefaultFaces(names: readonly string[], fallback?: FontFallback) {
	if (names.some(knownToWord) || wordSymbolFace(names, fallback)) return undefined;
	if (fallback?.symbol) return WORD_DEFAULT_SANS;
	return !fallback || fallback.familyClass === 'roman' ? WORD_DEFAULT_SERIF : WORD_DEFAULT_SANS;
}

/**
 * The face Word draws `family` with when it neither has nor knows the font (Cambria or Calibri),
 * or `undefined`: whose missing-glyph box a private-use code is drawn as without that face's file.
 */
export function wordDefaultFamily(family: string, fallback?: FontFallback): string | undefined {
	return wordDefaultFaces(familyKeys(family, fallback), fallback)?.[0];
}
