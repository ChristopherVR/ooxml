/**
 * The font files a host supplies for a PDF export, and which of them writes and measures a
 * family the document asks for: its own file, else the host's mapping, else the first supplied
 * metric-compatible or usual substitute (Carlito for Calibri, Liberation Serif for Times New
 * Roman...), as Word falls back when a font is not installed. DOM-free.
 */
import type { LayoutFontSpec } from '../layout/measure';
import type { FontFallback } from '../font-table';
import type { PdfFontFile } from '../../pdf/write/pdf-embedded-font';
import {
	getSubstituteFonts,
	hasDirectSubstitution,
	parsePanoseString,
	stripFontStyleSuffix,
	METRIC_FONT_SUBSTITUTES,
	parseTrueType,
	type TrueTypeFont,
} from '../../text/index';
import { isWordSymbolFont } from '../../text/symbol-font-names';
import { wordSymbolSubstitute } from './word-symbol-substitute';

/** Where the file that stands in for a family came from. */
export type DocxPdfFontSource = 'supplied' | 'mapping' | 'altName' | 'substitute';

export interface DocxPdfFontMatch {
	/** The family of the supplied file that writes and measures the text. */
	family: string;
	source: DocxPdfFontSource;
}

/** A parsed supplied file. */
export interface FontFace {
	family: string;
	bold: boolean;
	italic: boolean;
	font: TrueTypeFont;
}

const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);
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
function familyKeys(family: string, fallback?: FontFallback): string[] {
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
const knownToWord = (name: string) =>
	Object.hasOwn(METRIC_FONT_SUBSTITUTES, name) ||
	hasDirectSubstitution(name) ||
	hasDirectSubstitution(stripFontStyleSuffix(name) ?? name) ||
	isWordSymbolFont(name);

/** The symbol font Word draws a symbol font it lacks with (#734), else `undefined`. */
const wordSymbolFace = (names: readonly string[], fallback?: FontFallback) =>
	fallback?.symbol && !names.some(knownToWord)
		? wordSymbolSubstitute(fallback.panose, fallback.familyClass)
		: undefined;

/** Word's default faces for a font it neither has nor knows (`names`), else `undefined`. */
function wordDefaultFaces(names: readonly string[], fallback?: FontFallback) {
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

/** The supplied fonts, parsed once, and the family each document family resolves to. */
export class DocxPdfFontFiles {
	readonly faces: FontFace[];
	readonly #byFamily = new Map<string, FontFace[]>();
	readonly #mapping: ReadonlyMap<string, string>;
	readonly #matches = new Map<string, DocxPdfFontMatch | undefined>();

	constructor(files: readonly PdfFontFile[], substitutions: Readonly<Record<string, string>> = {}) {
		this.faces = files.flatMap((file) => {
			const font = parseTrueType(file.data);
			return font ? [{ family: file.family, bold: !!file.bold, italic: !!file.italic, font }] : [];
		});
		for (const face of this.faces) {
			const list = this.#byFamily.get(key(face.family)) ?? [];
			list.push(face);
			this.#byFamily.set(key(face.family), list);
		}
		this.#mapping = new Map(
			Object.entries(substitutions).map(([from, to]) => [key(from), key(to)] as const),
		);
	}

	/** Which supplied family writes `family` (the first of a CSS list that resolves), if any. */
	match(family: string, fallback?: FontFallback): DocxPdfFontMatch | undefined {
		const cacheKey = fallback
			? `${family}\u0000${fallback.alternate ?? ''}\u0000${fallback.panose ?? ''}\u0000${fallback.familyClass ?? ''}\u0000${fallback.symbol ? 1 : 0}`
			: `${family}\u0001`;
		if (this.#matches.has(cacheKey)) return this.#matches.get(cacheKey);
		const found = this.#resolve(family, fallback);
		this.#matches.set(cacheKey, found);
		return found;
	}

	#resolve(family: string, fallback?: FontFallback): DocxPdfFontMatch | undefined {
		const names = familyKeys(family);
		const supplied = (name: string) => this.#byFamily.get(name)?.[0]?.family;
		for (const name of names) {
			const own = supplied(name);
			if (own) return { family: own, source: 'supplied' };
		}
		for (const name of names) {
			const mapped = this.#mapping.get(name);
			const file = mapped ? supplied(mapped) : undefined;
			if (file) return { family: file, source: 'mapping' };
		}
		const alternate = fallback?.alternate && key(fallback.alternate);
		const alternateFace = alternate && supplied(alternate);
		if (alternateFace) return { family: alternateFace, source: 'altName' };
		const tried = alternate ? [...names, alternate] : names;
		const substitute = (candidates: readonly string[]): DocxPdfFontMatch | undefined => {
			for (const candidate of candidates) {
				if (GENERIC.has(key(candidate))) continue;
				const file = supplied(key(candidate));
				if (file) return { family: file, source: 'substitute' };
			}
			return undefined;
		};
		const metric = (name: string) =>
			Object.hasOwn(METRIC_FONT_SUBSTITUTES, name) ? METRIC_FONT_SUBSTITUTES[name]!.fallbacks : [];
		// The substitutes known for the name itself (metric clones, the substitution map, the
		// family of a full font name), then for a known family it starts with ("Helvetica 55
		// Roman", which Word draws with Arial), then Word's default for the font's class, then the
		// class its PANOSE suggests.
		for (const name of tried) {
			const found = substitute([...metric(name), ...getSubstituteFonts(name)]);
			if (found) return found;
		}
		for (const name of tried) {
			const words = name.split(/\s+/);
			for (let count = words.length - 1; count > 0; count--) {
				const prefix = words.slice(0, count).join(' ');
				const known = hasDirectSubstitution(prefix) ? getSubstituteFonts(prefix) : [];
				const found = substitute([prefix, ...metric(prefix), ...known]);
				if (found) return found;
			}
		}
		// Only for a font nothing above knows: a known one is a font Word has. A symbol font takes
		// the symbol font Word puts in its place only when that font's file is supplied (none ships).
		const symbol = wordSymbolFace(tried, fallback);
		if (symbol) {
			const found = substitute([symbol]);
			if (found) return found;
		}
		const defaults = wordDefaultFaces(tried, fallback);
		const found = defaults && substitute(defaults);
		if (found) return found;
		const panose = parsePanoseString(fallback?.panose);
		for (const name of panose ? tried : []) {
			const found = substitute(getSubstituteFonts(name, panose));
			if (found) return found;
		}
		return undefined;
	}

	/** Match the character's presentation before other supplied faces. */
	glyphFallback(grapheme: string, spec: LayoutFontSpec): string | undefined {
		const codes = [...grapheme.replace(/[\uFE0E\uFE0F\u200D]/g, '')].map((char) =>
			char.codePointAt(0)!,
		);
		if (
			!codes.length ||
			codes.every((code) => code <= 0x20) ||
			codes.some((code) => code >= 0xe000 && code <= 0xf8ff)
		)
			return undefined;
		const own = this.match(spec.family, spec.fallback);
		// Leave standard PDF font text in its regular face when the requested family is absent.
		if (!own && codes.every((code) => code <= 0xff)) return undefined;
		const named = own && this.face(own.family, !!spec.bold, !!spec.italic);
		const covers = (face: FontFace | undefined) =>
			face && codes.every((code) => face.font.glyphFor(code));
		if (named?.font.symbolEncoded || covers(named)) return undefined;
		const emoji =
			!grapheme.includes('\uFE0E') &&
			(grapheme.includes('\uFE0F') || /\p{Emoji_Presentation}/u.test(grapheme));
		const preferred = this.face(
			emoji ? 'Segoe UI Emoji' : 'Segoe UI Symbol',
			!!spec.bold,
			!!spec.italic,
		);
		if (covers(preferred)) return preferred?.family;
		return this.faces.find((face) => !face.font.symbolEncoded && covers(face))?.family;
	}

	/** The supplied face for `family` in the closest style (regular stands in for bold). */
	face(family: string, bold: boolean, italic: boolean): FontFace | undefined {
		const faces = this.#byFamily.get(key(family));
		if (!faces) return undefined;
		const score = (face: FontFace) =>
			(face.bold === bold ? 2 : 0) + (face.italic === italic ? 1 : 0);
		return faces.reduce((best, face) => (score(face) > score(best) ? face : best));
	}
}
