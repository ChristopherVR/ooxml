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
	parsePanoseString,
	METRIC_FONT_SUBSTITUTES,
	parseTrueType,
	type TrueTypeFont,
} from '../../text/index';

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
// Word's PDF uses Calibri for missing NexusSansOT, including for the paragraph mark.
const WORD_FONT_SUBSTITUTES: ReadonlyMap<string, readonly string[]> = new Map([
	['nexussansot', ['Calibri', 'Carlito']],
]);
const key = (family: string) =>
	family
		.trim()
		.replace(/^['"]|['"]$/g, '')
		.toLowerCase();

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
		const cacheKey = `${family}\u0000${fallback?.alternate ?? ''}\u0000${fallback?.panose ?? ''}`;
		if (this.#matches.has(cacheKey)) return this.#matches.get(cacheKey);
		const found = this.#resolve(family, fallback);
		this.#matches.set(cacheKey, found);
		return found;
	}

	#resolve(family: string, fallback?: FontFallback): DocxPdfFontMatch | undefined {
		const names = family
			.split(',')
			.flatMap((name) => {
				// LibreOffice can save a localized East Asian family and its English alias together.
				return name.includes(';') ? [name, ...name.split(';')] : [name];
			})
			.map(key)
			.filter(Boolean);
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
		for (const name of alternate ? [...names, alternate] : names) {
			const candidates = [
				...(WORD_FONT_SUBSTITUTES.get(name) ?? []),
				...(Object.hasOwn(METRIC_FONT_SUBSTITUTES, name)
					? METRIC_FONT_SUBSTITUTES[name]!.fallbacks
					: []),
				...getSubstituteFonts(name, parsePanoseString(fallback?.panose)),
			];
			for (const candidate of candidates) {
				if (GENERIC.has(key(candidate))) continue;
				const file = supplied(key(candidate));
				if (file) return { family: file, source: 'substitute' };
			}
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
