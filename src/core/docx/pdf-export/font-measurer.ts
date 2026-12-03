/**
 * A text measurer built from font files, for laying a document out without a canvas (in Node):
 * advance widths from `hmtx`, pair kerning from `GPOS`/`kern` only where Word kerns (a run's
 * "Kerning for fonts" at or above its threshold, `w:kern`), and the single line height Windows
 * gives Word (see `verticalEm`), which is the CSS normal line height the canvas measurer reads for
 * the same fonts on Windows. A family with no supplied file resolves through `DocxPdfFontFiles` (host mapping,
 * then the substitution table); one that resolves to no file is estimated (`families` says
 * which). DOM-free.
 */
import { createFakeMeasurer, type LayoutFontSpec, type TextMeasurer } from '../layout/index';
import type { PdfFontFile } from '../../pdf/write/pdf-embedded-font';
import { designTextWidthEm, isEastAsianChar, officeFontVerticalMetrics } from '../../text/index';
import {
	namedFontVerticalMetrics,
	type VerticalMetrics,
} from '../../text/font-metrics/vertical-metrics';
import type { PdfPairKerning, PdfSymbolGlyph } from '../../pdf/write/pdf-embedded-font';
import { pairKerning, type PairKerning } from '../../text/truetype/kerning';
import { substituteLigatures } from '../../text/truetype/ligature-substitution';
import { ligatureFeatureTags } from '../ligatures';
import { smallCapsRuns } from '../caps-display';
import { DocxPdfFontFiles, type DocxPdfFontMatch, type FontFace } from './font-files';

export interface FontFileMeasurer extends TextMeasurer {
	readonly files: DocxPdfFontFiles;
	/**
	 * Every family measured so far, with the supplied file that measured it (`undefined` when it
	 * was estimated: no supplied file and no supplied substitute).
	 */
	readonly families: ReadonlyMap<string, DocxPdfFontMatch | undefined>;
}

export interface FontFileMeasurerOptions {
	/** Host mapping from a document family to a supplied family (`{ Calibri: 'Carlito' }`). */
	substitutions?: Readonly<Record<string, string>>;
	/** Measures a family that resolves to no file; Office's measured advances, else a formula. */
	estimate?: TextMeasurer;
	/** Lets a symbol font's file measure the Unicode equivalents of its pictures (list labels). */
	symbolGlyph?: PdfSymbolGlyph;
	/** Reads the same kerning data that PDF painting will use. */
	pairKerning?: PdfPairKerning;
}

/** Word adds 76/256 em of leading, split across the baseline, to these legacy fonts. */
function wordEastAsianVerticalEm({
	authoredFamily,
	family,
}: LayoutFontSpec): VerticalMetrics | undefined {
	const metrics = namedFontVerticalMetrics(authoredFamily ?? family);
	return metrics
		? { ascent: metrics.ascent + 38 / 256, descent: metrics.descent + 38 / 256 }
		: undefined;
}

/**
 * Estimates text in a family with no file: the advance widths measured from the Office fonts
 * (`text/font-metrics`) where the family is one of them, else the fake measurer's formula.
 */
export function createEstimatedMeasurer(): TextMeasurer {
	const fake = createFakeMeasurer();
	const vertical = (font: LayoutFontSpec) =>
		wordEastAsianVerticalEm(font) ?? officeFontVerticalMetrics(font.family);
	return {
		widthOf(text, font) {
			const em = designTextWidthEm(text.replace(/[\t\n]/g, ''), font.family, !!font.bold);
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
					width += fake.widthOf(char, font);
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
	};
}

/**
 * A face's single line height and the ascent within it, in em: the typographic metrics when the
 * font sets `USE_TYPO_METRICS`, else `usWinAscent + usWinDescent` plus the part of the `hhea` line
 * gap they leave out, as Windows gives them to Word (measured: Noto Serif, which sets the flag,
 * advances 1.362 em per line in Word; Carlito and Liberation Serif, which do not, 1.221 and 1.15).
 * Without the flag the leading goes above the text, as Word's Save as PDF places it; with it the
 * typographic gap is split above and below, as the canvas measurer places it.
 */
function verticalEm(face: FontFace): { height: number; ascent: number } {
	const { font } = face;
	const em = font.unitsPerEm;
	const typo = font.typoMetrics;
	if (typo) {
		const gap = Math.max(0, typo.lineGap);
		return {
			height: (typo.ascent - typo.descent + gap) / em,
			ascent: (typo.ascent + gap / 2) / em,
		};
	}
	const hhea = font.ascent - font.descent;
	if (font.winAscent === undefined || font.winDescent === undefined) {
		const gap = Math.max(0, font.lineGap);
		return { height: (hhea + gap) / em, ascent: (font.ascent + gap / 2) / em };
	}
	const win = font.winAscent + font.winDescent;
	const leading = Math.max(0, font.lineGap - (win - hhea));
	// Word puts all of that leading above the ascent (#382: Times New Roman and Arial, 8 to 72 pt).
	return { height: (win + leading) / em, ascent: (font.winAscent + leading) / em };
}

/** See the module comment. */
export function createFontFileMeasurer(
	fonts: readonly PdfFontFile[] | DocxPdfFontFiles,
	options: FontFileMeasurerOptions = {},
): FontFileMeasurer {
	const files =
		fonts instanceof DocxPdfFontFiles ? fonts : new DocxPdfFontFiles(fonts, options.substitutions);
	const estimate = options.estimate ?? createEstimatedMeasurer();
	const readKerning = options.pairKerning ?? pairKerning;
	const families = new Map<string, DocxPdfFontMatch | undefined>();
	const faceCache = new Map<string, FontFace | undefined>();
	const verticalCache = new Map<FontFace, { height: number; ascent: number }>();
	const kerning = new Map<FontFace, PairKerning | undefined>();
	const widths = new Map<string, number>();
	const emWidths = new Map<string, number>();
	const faceOf = (font: LayoutFontSpec): FontFace | undefined => {
		const faceKey = `${font.family}\u0000${font.fallback ?? ''}\u0000${font.bold ? 1 : 0}${font.italic ? 1 : 0}`;
		if (faceCache.has(faceKey)) return faceCache.get(faceKey);
		const match = files.match(font.family, font.fallback);
		if (!families.has(font.family)) families.set(font.family, match);
		const resolved = match && files.face(match.family, !!font.bold, !!font.italic);
		if (faceCache.size >= 256) faceCache.delete(faceCache.keys().next().value!);
		faceCache.set(faceKey, resolved);
		return resolved;
	};
	const kernOf = (face: FontFace) => {
		if (!kerning.has(face)) kerning.set(face, readKerning(face.font));
		return kerning.get(face);
	};
	/** Width in em of `text` in `face`; characters the face lacks are estimated. */
	const faceWidth = (text: string, face: FontFace, spec: LayoutFontSpec, kern: boolean) => {
		const { font } = face;
		const pairs = kern ? kernOf(face) : undefined;
		const symbolGlyph = options.symbolGlyph;
		const shaped =
			spec.ligatures && !font.symbolEncoded
				? substituteLigatures(font, text, ligatureFeatureTags(spec.ligatures))
				: undefined;
		let units = 0;
		let previous = 0;
		if (shaped) {
			for (const { glyph } of shaped) {
				units += font.advance(glyph);
				if (pairs && previous) units += pairs(previous, glyph);
				previous = glyph;
			}
			return { em: units / font.unitsPerEm, hasMissing: false };
		}
		let missing = '';
		for (let i = 0; i < text.length; i++) {
			let code = text.charCodeAt(i);
			let step = 1;
			if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
				const low = text.charCodeAt(i + 1);
				if (low >= 0xdc00 && low <= 0xdfff) {
					code = 0x10000 + ((code - 0xd800) << 10) + (low - 0xdc00);
					step = 2;
				}
			}
			if (code === 9 || code === 10 || code === 13) {
				previous = 0;
				continue;
			}
			const at = code === 0xa0 ? 32 : code;
			const glyph = symbolGlyph ? symbolGlyph(font, face.family, at) : font.glyphFor(at);
			if (!glyph) {
				// Word draws a private-use code a text font has no glyph for, and any character a
				// symbol font has none for, as the font's glyph 0 (#430).
				if ((at >= 0xe000 && at <= 0xf8ff) || font.symbolEncoded) {
					units += font.advance(0);
					previous = 0;
					if (step === 2) i++;
					continue;
				}
				missing += step === 2 ? text.slice(i, i + 2) : text[i]!;
				previous = 0;
				if (step === 2) i++;
				continue;
			}
			units += font.advance(glyph);
			if (pairs && previous) units += pairs(previous, glyph);
			previous = glyph;
			if (step === 2) i++;
		}
		const em = units / font.unitsPerEm;
		return missing
			? { em: em + estimate.widthOf(missing, spec) / spec.sizePx, hasMissing: true }
			: { em, hasMissing: false };
	};
	const measure = (raw: string, spec: LayoutFontSpec): number => {
		const text =
			raw.includes('\uFE0F') || raw.includes('\uFE0E') ? raw.replace(/[\uFE0E\uFE0F]/g, '') : raw;
		const face = faceOf(spec);
		if (!face) return estimate.widthOf(text, spec);
		const kern = spec.kerning === 'normal';
		if (!spec.smallCaps) {
			const emKey = `${spec.family}\u0000${spec.fallback ?? ''}\u0000${spec.bold ? 1 : 0}${spec.italic ? 1 : 0}${kern ? 1 : 0}\u0000${spec.ligatures ?? ''}\u0000${text}`;
			const cachedEm = emWidths.get(emKey);
			if (cachedEm !== undefined) return cachedEm * spec.sizePx;
			const res = faceWidth(text, face, spec, kern);
			if (!res.hasMissing) {
				if (emWidths.size >= 20000) emWidths.delete(emWidths.keys().next().value!);
				emWidths.set(emKey, res.em);
			}
			return res.em * spec.sizePx;
		}
		let width = 0;
		for (const run of smallCapsRuns(text, spec.sizePx))
			width += faceWidth(run.text, face, { ...spec, sizePx: run.sizePx }, kern).em * run.sizePx;
		return width;
	};
	const vertical = (spec: LayoutFontSpec) => {
		const named = wordEastAsianVerticalEm(spec);
		if (named) return { height: named.ascent + named.descent, ascent: named.ascent };
		const face = faceOf(spec);
		if (!face) return undefined;
		let cached = verticalCache.get(face);
		if (!cached) {
			cached = verticalEm(face);
			verticalCache.set(face, cached);
		}
		return cached;
	};
	return {
		files,
		families,
		widthOf(text, spec) {
			const cacheKey = `${spec.family}\u0000${spec.fallback?.alternate ?? ''}\u0000${spec.fallback?.panose ?? ''}\u0000${spec.sizePx}\u0000${spec.bold ? 1 : 0}${spec.italic ? 1 : 0}${spec.kerning === 'normal' ? 1 : 0}${spec.smallCaps ? 1 : 0}\u0000${spec.ligatures ?? ''}\u0000${text}`;
			let width = widths.get(cacheKey);
			if (width === undefined) {
				width = measure(text, spec);
				if (widths.size >= 20000) widths.delete(widths.keys().next().value!);
				widths.set(cacheKey, width);
			}
			return width;
		},
		lineHeightOf(spec) {
			const metrics = vertical(spec);
			return metrics ? metrics.height * spec.sizePx : estimate.lineHeightOf(spec);
		},
		ascentOf(spec) {
			const metrics = vertical(spec);
			if (metrics) return metrics.ascent * spec.sizePx;
			return estimate.ascentOf?.(spec) ?? estimate.lineHeightOf(spec) * 0.8;
		},
	};
}
