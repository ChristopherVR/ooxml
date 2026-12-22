/**
 * Unicode script detection for font fallback.
 *
 * Classifies code points into the font groups historically used by the
 * PowerPoint viewer. This block-based heuristic is not a Unicode Script
 * property implementation or Word's language/hint/bidi font-slot selection.
 * It does not choose or load fonts, shape glyphs or modify document models.
 */

/** OOXML font script category. */
export type FontScriptCategory = 'latin' | 'eastAsia' | 'complexScript' | 'symbol';

/**
 * Detect the OOXML font script category for a single character.
 *
 * Uses Unicode block ranges to determine if a character belongs to:
 * - Latin (Basic Latin, Latin Extended, Greek, Cyrillic, etc.)
 * - East Asian (CJK Unified Ideographs, Hiragana, Katakana, Hangul, etc.)
 * - Complex Script (Arabic, Hebrew, Devanagari, Thai, etc.)
 * - Symbol (Dingbats, Mathematical, etc.)
 */
export function detectFontScript(codePoint: number): FontScriptCategory {
	// CJK radicals and ideographs, the kana and CJK punctuation between them, Hangul syllables,
	// compatibility ideographs and forms, half and full width forms, and extensions B to F.
	if (
		(codePoint >= 0x2e80 && codePoint <= 0x9fff) ||
		(codePoint >= 0xac00 && codePoint <= 0xd7af) ||
		(codePoint >= 0xf900 && codePoint <= 0xfaff) ||
		(codePoint >= 0xfe30 && codePoint <= 0xfe4f) ||
		(codePoint >= 0xff00 && codePoint <= 0xffef) ||
		(codePoint >= 0x20000 && codePoint <= 0x2fa1f)
	) {
		return 'eastAsia';
	}

	// Hebrew, Arabic, Syriac, Thaana, NKo and Samaritan; the Indic scripts, Thai, Lao, Tibetan,
	// Myanmar and Georgian; Khmer; Arabic presentation forms A and B.
	if (
		(codePoint >= 0x0590 && codePoint <= 0x083f) ||
		(codePoint >= 0x0900 && codePoint <= 0x10ff) ||
		(codePoint >= 0x1780 && codePoint <= 0x17ff) ||
		(codePoint >= 0xfb50 && codePoint <= 0xfdff) ||
		(codePoint >= 0xfe70 && codePoint <= 0xfeff)
	) {
		return 'complexScript';
	}

	// Symbol ranges
	if (
		(codePoint >= 0x2190 && codePoint <= 0x21ff) || // Arrows
		(codePoint >= 0x2200 && codePoint <= 0x22ff) || // Mathematical operators
		(codePoint >= 0x2300 && codePoint <= 0x23ff) || // Misc technical
		(codePoint >= 0x2500 && codePoint <= 0x257f) || // Box drawing
		(codePoint >= 0x2580 && codePoint <= 0x259f) || // Block elements
		(codePoint >= 0x25a0 && codePoint <= 0x25ff) || // Geometric shapes
		(codePoint >= 0x2600 && codePoint <= 0x26ff) || // Misc symbols
		(codePoint >= 0x2700 && codePoint <= 0x27bf) || // Dingbats
		(codePoint >= 0xe000 && codePoint <= 0xf8ff) || // Private Use Area
		(codePoint >= 0x1f000 && codePoint <= 0x1f9ff) // Emoji/symbols
	) {
		return 'symbol';
	}

	// Default: Latin (includes Basic Latin, Latin Extended, Greek, Cyrillic)
	return 'latin';
}

/** Whether every UTF-16 unit of `text` is ASCII. */
export function isAscii(text: string): boolean {
	for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) > 0x7f) return false;
	return true;
}

const isAsciiAlphanumeric = (code: number): boolean =>
	(code >= 0x30 && code <= 0x39) ||
	(code >= 0x41 && code <= 0x5a) ||
	(code >= 0x61 && code <= 0x7a);

/** A contiguous run of characters sharing the same font script category. */
export interface ScriptRun {
	text: string;
	script: FontScriptCategory;
	/** UTF-16 offset in the original string, matching JavaScript string slicing. */
	startIndex: number;
}

/**
 * Segment a string into runs of the same font script category.
 * Adjacent characters with the same script are grouped together.
 * Whitespace and ASCII punctuation inherit the previous run's script.
 */
export function segmentByScript(text: string): ScriptRun[] {
	if (!text) {
		return [];
	}
	// ASCII is Latin throughout (its neutral characters join the Latin run around them).
	if (isAscii(text)) return [{ text, script: 'latin', startIndex: 0 }];

	const runs: ScriptRun[] = [];
	let currentScript: FontScriptCategory | null = null;
	let currentStart = 0;
	let currentText = '';

	for (let i = 0; i < text.length; i++) {
		const codePoint = text.codePointAt(i);
		if (codePoint === undefined) {
			continue;
		}

		// Skip surrogate pair second code unit
		const charLength = codePoint > 0xffff ? 2 : 1;
		const char = text.substring(i, i + charLength);

		// Whitespace/punctuation in ASCII range inherits previous script
		const isNeutral = codePoint <= 0x7f && !isAsciiAlphanumeric(codePoint);
		const script: FontScriptCategory = isNeutral
			? (currentScript ?? 'latin')
			: detectFontScript(codePoint);

		if (script !== currentScript && currentScript !== null) {
			runs.push({
				text: currentText,
				script: currentScript,
				startIndex: currentStart,
			});
			currentStart = i;
			currentText = '';
		}

		currentScript = script;
		currentText += char;

		if (charLength === 2) {
			i++;
		} // skip surrogate pair
	}

	if (currentText && currentScript) {
		runs.push({
			text: currentText,
			script: currentScript,
			startIndex: currentStart,
		});
	}

	return runs;
}

/**
 * Resolve the font family for a given script category from available fonts.
 * Falls back to latin when a script-specific font is not available.
 */
export function resolveFontForScript(
	script: FontScriptCategory,
	fonts: {
		latin?: string;
		eastAsia?: string;
		complexScript?: string;
		symbol?: string;
	},
): string | undefined {
	switch (script) {
		case 'latin':
			return fonts.latin;
		case 'eastAsia':
			return fonts.eastAsia || fonts.latin;
		case 'complexScript':
			return fonts.complexScript || fonts.latin;
		case 'symbol':
			return fonts.symbol || fonts.latin;
	}
}

/**
 * Check whether per-script fonts are actually different from the base latin font.
 * Returns `true` when at least one script-specific font differs.
 */
export function hasDistinctScriptFonts(fonts: {
	latin?: string;
	eastAsia?: string;
	complexScript?: string;
	symbol?: string;
}): boolean {
	const base = fonts.latin;
	if (!base) {
		return false;
	}
	return (
		(Boolean(fonts.eastAsia) && fonts.eastAsia !== base) ||
		(Boolean(fonts.complexScript) && fonts.complexScript !== base) ||
		(Boolean(fonts.symbol) && fonts.symbol !== base)
	);
}
