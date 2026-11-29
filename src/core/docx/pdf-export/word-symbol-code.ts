/**
 * The symbol code Word draws for a character a symbol-encoded font (Wingdings, Symbol, Webdings:
 * fonts with only the Windows symbol `cmap`) has no glyph for. Measured from Word 16's Save as PDF
 * of each code point of U+0100..U+05FF and U+1E00..U+2BFF and of 14 blocks of U+E000..U+F8FF in
 * Wingdings (8,656 characters; 4,320 of them also in Symbol, #430): Word writes the character as a
 * code U+F020..U+F0FF of the font, whose own glyph (or missing-glyph box) then shows. DOM-free.
 */
import type { PdfSymbolGlyph } from '../../pdf/write/pdf-embedded-font';

/** The Windows code pages Word tries, in order; the first that has the character gives its byte. */
const CODE_PAGES = [1252, 1250, 1251, 1253, 1254, 1255, 1256, 1257];
/** Characters no code page has that Word writes as a close byte (a base letter, a spacing accent). */
const NEAREST: Readonly<Record<number, number>> = {
	0x01a0: 0x4f,
	0x01a1: 0x6f,
	0x01af: 0x55,
	0x01b0: 0x75,
	0x0300: 0x60,
	0x0301: 0xb4,
	0x0303: 0x7e,
	0x034f: 0x20,
};

let bytes: Map<number, number> | undefined;
/** Each character of the code pages above U+00FF, with its byte in the first page that has it. */
function codePageBytes(): Map<number, number> {
	if (bytes) return bytes;
	bytes = new Map();
	for (const page of CODE_PAGES) {
		let decoder: TextDecoder;
		try {
			decoder = new TextDecoder(`windows-${page}`);
		} catch {
			continue;
		}
		for (let byte = 0x80; byte <= 0xff; byte++) {
			const code = decoder.decode(Uint8Array.of(byte)).codePointAt(0)!;
			if (code > 0xff && code !== 0xfffd && !bytes.has(code)) bytes.set(code, byte);
		}
	}
	return bytes;
}

const within = (code: number, first: number, last: number) => code >= first && code <= last;
/**
 * The ranges measured, less the zero width and direction marks and the line and paragraph
 * separators, which draw no glyph of their own in Word's PDF.
 */
const measured = (code: number) =>
	(within(code, 0x100, 0x5ff) || within(code, 0x1e00, 0x2bff) || within(code, 0xe000, 0xf8ff)) &&
	!within(code, 0x200b, 0x200f) &&
	!within(code, 0x2028, 0x202e);
/**
 * Characters Word keeps (the font's box shows): emoji, nonspacing marks, the tone letters, the
 * Hebrew block outside windows-1255 and the combining marks for symbols.
 */
const kept = (code: number, char: string) =>
	/\p{Emoji}|\p{Mn}/u.test(char) ||
	within(code, 0x2e5, 0x2e9) ||
	within(code, 0x590, 0x5ff) ||
	within(code, 0x20d0, 0x20ff);

/**
 * The code U+F020..U+F0FF Word writes for `code` in a symbol-encoded font that does not map it,
 * or `undefined` when Word keeps the character or it lies outside the ranges measured (U+00FF and
 * below are the font's own codes). A code page character is its byte (U+0141 is 0xA3 in
 * windows-1250), any other its low byte (U+2B9A is U+F09A), a control byte a space; a tab byte
 * keeps the character.
 */
export function wordSymbolCode(code: number): number | undefined {
	const char = String.fromCharCode(code);
	if (!measured(code)) return undefined;
	const byte = codePageBytes().get(code) ?? NEAREST[code];
	if (byte !== undefined) return 0xf000 + byte;
	const low = code & 0xff;
	if (kept(code, char) || low === 9) return undefined;
	return 0xf000 + Math.max(low, 0x20);
}

/**
 * `glyph` (a symbol font file's lookup) that also draws, for a character the file does not map,
 * the glyph of the code Word writes for it (#430).
 */
export function wordSymbolGlyph(
	glyph: PdfSymbolGlyph = (font, _family, code) => font.glyphFor(code),
): PdfSymbolGlyph {
	return (font, family, code) => {
		const own = glyph(font, family, code);
		const word = own || !font.symbolEncoded ? undefined : wordSymbolCode(code);
		return word === undefined ? own : font.glyphFor(word);
	};
}
