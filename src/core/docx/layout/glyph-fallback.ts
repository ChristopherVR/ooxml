import type { LayoutRun } from './input';
import type { LayoutReviewOptions } from './review-display';
import { fontOf } from './paragraph-tokens';
import type { EmbeddedFontRef } from '../font-table';
import { knownToWord, wordDefaultFaces } from '../word-default-faces';
import { officeFontVerticalMetrics } from '../../text/font-metrics/vertical-metrics';
import { wordSymbolFallbackFamily } from './word-symbol-fallback';
import { isWordSymbolFont } from '../../text/symbol-font-names';

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** Preserves the source character positions when a run needs more than one font. */
export function runsWithGlyphFallback(
	run: LayoutRun,
	choose: LayoutReviewOptions['fontForGrapheme'],
): LayoutRun[] {
	if (
		!choose ||
		run.hidden ||
		run.synthetic ||
		run.marker ||
		run.object ||
		!run.text ||
		/^[\x00-\x7f]*$/.test(run.text) ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length)
	)
		return [run];
	const font = fontOf(run);
	const groups: { family: string; text: string }[] = [];
	for (const { segment } of graphemes.segment(run.text)) {
		const family = choose(segment, font) ?? font.family;
		const last = groups.at(-1);
		if (last?.family === family) last.text += segment;
		else groups.push({ family, text: segment });
	}
	if (groups.length === 1 && groups[0]?.family === font.family) return [run];
	const { breakAfter, fontFallback, ...style } = run;
	return groups.map(({ family, text }, index) => ({
		...style,
		text,
		fontFamily: family,
		...(family === font.family
			? {}
			: { authoredFontFamily: run.authoredFontFamily ?? font.family }),
		sourceLength: text.length,
		...(family === font.family && fontFallback ? { fontFallback } : {}),
		...(index === groups.length - 1 && breakAfter ? { breakAfter } : {}),
	}));
}

/**
 * Fonts Word neither has nor downloads, whatever the browser has: Google Docs' list bullet fonts.
 * Word draws them with the font table alternate (M-150: "Noto Sans Symbols", altName Calibri, its
 * "●" bullets on Calibri's line, 25.7 pt at 14 pt and 1.5 lines; the browser's copy, which lacks
 * "●", makes the line its own 2.05 em), else with its default face for the font's class.
 */
const WORD_ABSENT_FAMILIES = new Set(['noto sans symbols', 'noto sans symbols 2']);

/**
 * `run` in the face Word draws it with when Word lacks its font (`WORD_ABSENT_FAMILIES`) and the
 * document does not embed it (`embeddedFamilies`, lower-cased).
 */
export function runInWordFace(run: LayoutRun, embeddedFamilies: ReadonlySet<string>): LayoutRun {
	const own = run.fontFamily?.trim().toLowerCase();
	if (!own || !WORD_ABSENT_FAMILIES.has(own) || embeddedFamilies.has(own)) return run;
	const alternate = run.fontFallback?.alternate?.trim();
	const known =
		alternate &&
		(knownToWord(alternate.toLowerCase()) || officeFontVerticalMetrics(alternate) !== undefined);
	const { alternate: _alternate, ...rest } = run.fontFallback ?? {};
	const face = known
		? alternate
		: wordDefaultFaces([own], run.fontFallback ? rest : undefined)?.[0];
	if (!face) return run;
	const { fontFallback: _fontFallback, ...style } = run;
	return {
		...style,
		fontFamily: face,
		authoredFontFamily: run.authoredFontFamily ?? run.fontFamily!,
	};
}

/** The family Word draws a character in when the run's embedded face lacks it. */
export const EMBEDDED_FALLBACK_FAMILY = 'Times New Roman';

/** The faces a document embeds whose character coverage was read, by lower-cased family. */
export type EmbeddedCoverage = ReadonlyMap<
	string,
	readonly { bold: boolean; italic: boolean; coverage: readonly number[] }[]
>;

/** `model.embeddedFonts` with their coverage, by family; `undefined` when none was read. */
export function embeddedCoverage(
	refs: readonly EmbeddedFontRef[] | undefined,
): EmbeddedCoverage | undefined {
	const map = new Map<string, { bold: boolean; italic: boolean; coverage: readonly number[] }[]>();
	for (const { family, bold, italic, coverage } of refs ?? []) {
		if (!coverage) continue;
		const key = family.trim().toLowerCase();
		const faces = map.get(key) ?? [];
		faces.push({ bold, italic, coverage });
		map.set(key, faces);
	}
	return map.size ? map : undefined;
}

/**
 * Splits `run` where its embedded face lacks the characters: Word draws those in Times New Roman
 * and lays the line out on that font, not on the embedded one (3054: "▪" missing from the "Noto
 * Sans Symbols" subset takes Times New Roman's line, 1.15 em, not the subset's 2.05 em; a face
 * that has the character keeps its own line, R-police-incorporee-7). White space draws nothing
 * and follows the characters beside it, so a "▪ " run is all Times New Roman.
 */
export function runsWithEmbeddedFallback(
	run: LayoutRun,
	embedded: EmbeddedCoverage | undefined,
): LayoutRun[] {
	if (
		!embedded ||
		!run.fontFamily ||
		run.hidden ||
		run.synthetic ||
		run.marker ||
		run.object ||
		!run.text ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length)
	)
		return [run];
	const faces = embedded.get(run.fontFamily.trim().toLowerCase());
	if (!faces?.length) return [run];
	const score = (face: { bold: boolean; italic: boolean }) =>
		(face.bold === !!run.bold ? 2 : 0) + (face.italic === !!run.italic ? 1 : 0);
	const { coverage } = faces.reduce((best, face) => (score(face) > score(best) ? face : best));
	const own = run.fontFamily;
	// Each grapheme's face: the run's, the fallback, or undefined for white space.
	const groups: { family: string | undefined; text: string }[] = [];
	for (const { segment } of graphemes.segment(run.text)) {
		const codes = [...segment.replace(/[︎️‍]/g, '')].map((char) => char.codePointAt(0)!);
		const family = /^\s+$/u.test(segment)
			? undefined
			: codes.every((code) => coverageIncludes(coverage, code))
				? own
				: EMBEDDED_FALLBACK_FAMILY;
		const last = groups.at(-1);
		if (last && (family === undefined || last.family === undefined || last.family === family)) {
			last.text += segment;
			last.family ??= family;
		} else groups.push({ family, text: segment });
	}
	if (!groups.some((group) => group.family === EMBEDDED_FALLBACK_FAMILY)) return [run];
	const { breakAfter, fontFallback, ...style } = run;
	return groups.map(({ family, text }, index) => ({
		...style,
		text,
		fontFamily: family ?? own,
		sourceLength: text.length,
		...(family !== EMBEDDED_FALLBACK_FAMILY && fontFallback ? { fontFallback } : {}),
		...(index === groups.length - 1 && breakAfter ? { breakAfter } : {}),
	}));
}

/** Whether the flattened `[first, last]` ranges include `code`. */
function coverageIncludes(ranges: readonly number[], code: number): boolean {
	let lo = 0;
	let hi = ranges.length / 2 - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >> 1;
		if (code < ranges[mid * 2]!) hi = mid - 1;
		else if (code > ranges[mid * 2 + 1]!) lo = mid + 1;
		else return true;
	}
	return false;
}

const SEGOE_UI_EMOJI = 'Segoe UI Emoji';

/**
 * Whether Word draws `grapheme` as a colour emoji: an emoji presentation character or a sequence
 * asking for one (U+FE0F), not one asking for text (U+FE0E).
 */
function isEmojiPresentation(grapheme: string): boolean {
	return (
		!grapheme.includes('\uFE0E') &&
		(grapheme.includes('\uFE0F') || /\p{Emoji_Presentation}/u.test(grapheme))
	);
}

/**
 * Splits `run` where its font lacks a symbol Word draws in another face (`wordSymbolFallbackFamily`):
 * Word lays the line out on that face too, so the line of "⇒" in Calibri is Cambria Math's, not
 * Calibri's (M-143). White space follows the characters beside it. A list label stays one run and
 * takes the face when every character it draws falls back to the same one. A face the document
 * embeds is Word's own (`runsWithEmbeddedFallback`). An emoji ("😀 ✅" in Calibri, Arial or Times New
 * Roman) is drawn in Segoe UI Emoji and lays the line out on its Windows metrics (R-emoji-ligne).
 * A run in a symbol font (Wingdings, Symbol) keeps every character: Word draws an emoji there as
 * the font's glyph 0 box and U+2B9A as the font's own U+F09A glyph (#430).
 */
export function runsWithWordSymbolFallback(
	run: LayoutRun,
	embedded?: EmbeddedCoverage,
): LayoutRun[] {
	if (
		!run.text ||
		(run.fontFamily && embedded?.has(run.fontFamily.trim().toLowerCase())) ||
		run.hidden ||
		run.object ||
		run.fontFallback?.symbol ||
		isWordSymbolFont(run.fontFamily) ||
		/^[\x00-↏]*$/.test(run.text) ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length) ||
		(run.synthetic && !run.marker)
	)
		return [run];
	const own = run.fontFamily;
	// A run already in an emoji or symbol face draws its emoji itself.
	const emojiFace = own && /^segoe ui (emoji|symbol)$/iu.test(own.trim()) ? own : SEGOE_UI_EMOJI;
	const groups: { family: string | undefined; text: string }[] = [];
	const shown = run.marker && !run.marker.picture ? run.text.slice(0, run.marker.length) : run.text;
	if (run.marker?.picture) return [run];
	for (const { segment } of graphemes.segment(shown)) {
		const family = /^\s+$/u.test(segment)
			? undefined
			: isEmojiPresentation(segment)
				? emojiFace
				: [...segment].length === 1
					? (wordSymbolFallbackFamily(segment, own, run.fontFallback) ?? own ?? '')
					: (own ?? '');
		const last = groups.at(-1);
		if (last && (family === undefined || last.family === undefined || last.family === family)) {
			last.text += segment;
			last.family ??= family;
		} else groups.push({ family, text: segment });
	}
	const fallback = (family: string | undefined) => family !== undefined && family !== (own ?? '');
	if (!groups.some((group) => fallback(group.family))) return [run];
	const authored = { authoredFontFamily: run.authoredFontFamily ?? own };
	if (run.marker) {
		if (groups.length !== 1) return [run];
		const { fontFallback: _fontFallback, ...style } = run;
		return [{ ...style, fontFamily: groups[0]!.family!, ...(own ? authored : {}) }];
	}
	const { breakAfter, fontFallback, ...style } = run;
	return groups.map(({ family, text }, index) => ({
		...style,
		text,
		...(fallback(family)
			? { fontFamily: family!, ...(own ? authored : {}) }
			: {
					...(own ? { fontFamily: own } : {}),
					...(fontFallback ? { fontFallback } : {}),
				}),
		sourceLength: text.length,
		...(index === groups.length - 1 && breakAfter ? { breakAfter } : {}),
	}));
}
