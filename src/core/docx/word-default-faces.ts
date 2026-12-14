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
import { wordSymbolSubstitute } from './word-symbol-substitute';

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

// A LibreOffice fallback list saved as one Latin family name ("Univers;Arial"): Word does not fall
// back to the second font, it looks the whole name up and honours only a first name its own alias
// table knows; any other is a font it neither has nor knows, drawn with its default face. Word 16
// (R-police-pv, R-police-pv-2, 51 names): "Univers;Arial", "Tahoma;Arial", "Calibri;Arial",
// "Georgia;Arial", "Liberation Mono;Courier New", "Nimbus Roman No9 L;Times New Roman" -> Cambria
// (2454); the first names below -> the faces listed ("Raleway;Times New Roman" -> Trebuchet MS).
const ARIAL = ['Arial', 'Liberation Sans', 'Arimo'];
const TIMES = ['Times New Roman', 'Liberation Serif', 'Tinos'];
const COURIER = ['Courier New', 'Liberation Mono', 'Cousine'];
const SEGOE = ['Segoe UI', 'Selawik'];
const SEMICOLON_ALIASES: Record<string, readonly string[]> = {
	arial: ARIAL,
	arialmt: ARIAL,
	'arial mt': ARIAL,
	'arial (w1)': ARIAL,
	arialnarrow: ARIAL,
	helvetica: ARIAL,
	geneva: ARIAL,
	andalus: ARIAL,
	'liberation sans': ARIAL,
	'times new roman': TIMES,
	'times-roman': TIMES,
	'liberation serif': TIMES,
	'cg times': TIMES,
	'courier new': COURIER,
	courier: COURIER,
	'calibri-bold': ['Calibri', 'Carlito'],
	palatino: ['Palatino Linotype'],
	raleway: ['Trebuchet MS'],
	eurostile: ['Agency FB'],
	'segoe ui': SEGOE,
	'lucida grande': SEGOE,
	'myriad pro cond': SEGOE,
	futura: ['Century Gothic', 'URW Gothic'],
};
// The same table for a plain name, where Word draws another face than the browser's own
// substitute: Word 16 (R-police-pv-2) draws "Futura" with Century Gothic (not its default face),
// "Palatino" with Palatino Linotype on Palatino Linotype's Windows metrics (the browser's hhea
// split puts the baseline 1.4 pt high at 12 pt), and "Times" with Times New Roman, which its PDF
// names "Times" (the embedded subset carries Times New Roman's tables: 1825/443 and 87 leading).
const PLAIN_ALIASES: Record<string, readonly string[]> = {
	palatino: ['Palatino Linotype'],
	futura: ['Century Gothic', 'URW Gothic'],
	times: TIMES,
};
/** The faces Word draws a plain family name its alias table maps with, else `undefined`. */
const plainAlias = (names: readonly string[]) => {
	const name = names[0];
	return name && Object.hasOwn(PLAIN_ALIASES, name) ? PLAIN_ALIASES[name] : undefined;
};
// Fonts Word lacks but knows by name, whatever their font table entry says: it draws them with its
// default face for their real class. Word 16 (R-police-auto): "Linux Libertine G" and "Linux
// Libertine Display G" (family auto, PANOSE 02000503..., as LibreOffice saves them) -> Cambria,
// while the same entry under an unknown name -> Calibri (M-112). Their Windows metrics in the
// Office table describe a face Word does not draw, so they give way to the default face's.
const NAMED_DEFAULT_FACES: Record<string, readonly string[]> = {
	'linux libertine g': WORD_DEFAULT_SERIF,
	'linux libertine display g': WORD_DEFAULT_SERIF,
};

/** The default faces Word draws a font it lacks but knows by name (`names[0]`) with, else `undefined`. */
export const wordNamedDefaultFaces = (names: readonly string[]) => {
	const first = names[0];
	return first && Object.hasOwn(NAMED_DEFAULT_FACES, first)
		? NAMED_DEFAULT_FACES[first]
		: undefined;
};

const LATIN_NAME = /^[\p{Script=Latin}\p{Script=Common}]+$/u;
const isLatinList = (name: string) => name.includes(';') && LATIN_NAME.test(name);

/** The faces Word draws a Latin `A;B` family name with when its table aliases `A`, else `undefined`. */
const semicolonAlias = (names: readonly string[]) => {
	const name = names[0];
	if (!name || !isLatinList(name)) return undefined;
	const first = key(name.split(';')[0]!);
	return Object.hasOwn(SEMICOLON_ALIASES, first) ? SEMICOLON_ALIASES[first] : undefined;
};

/** The lower-case names a family lists, and its font table alternate. */
export function familyKeys(family: string, fallback?: FontFallback): string[] {
	const names = family
		.split(',')
		.flatMap((name) => {
			// LibreOffice can save a localized East Asian family and its English alias together.
			// A Latin list is one name to Word (see SEMICOLON_ALIASES).
			return name.includes(';') && !isLatinList(name) ? [name, ...name.split(';')] : [name];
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

/**
 * Word's default faces for a font it neither has nor knows (`names`), the faces a Latin `A;B` name
 * aliases, else `undefined`.
 */
export function wordDefaultFaces(names: readonly string[], fallback?: FontFallback) {
	const alias = semicolonAlias(names) ?? plainAlias(names) ?? wordNamedDefaultFaces(names);
	if (alias) return alias;
	if (names.some(knownToWord) || wordSymbolFace(names, fallback)) return undefined;
	if (fallback?.symbol) return WORD_DEFAULT_SANS;
	return !fallback || fallback.familyClass === 'roman' ? WORD_DEFAULT_SERIF : WORD_DEFAULT_SANS;
}

/** Whether `faces` are Word's default faces for a font it lacks, rather than an alias's faces. */
export const isWordDefaultFaceList = (faces: readonly string[] | undefined): boolean =>
	faces === WORD_DEFAULT_SERIF || faces === WORD_DEFAULT_SANS;

/**
 * The face Word draws `family` with when it neither has nor knows the font (Cambria or Calibri),
 * or `undefined`: whose missing-glyph box a private-use code is drawn as without that face's file.
 */
export function wordDefaultFamily(family: string, fallback?: FontFallback): string | undefined {
	return wordDefaultFaces(familyKeys(family, fallback), fallback)?.[0];
}
