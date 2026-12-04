/**
 * The text Word 16's PDF export gives the pictures of a symbol-encoded font in its ToUnicode map,
 * measured from its PDFs of every code from F021 to F0FF in Symbol, Wingdings, Wingdings 2,
 * Wingdings 3 and Webdings (#734). A code is read as U+F0xx whether the text holds the byte (`ã`,
 * E3) or the private-use character (U+F0E3). Only the codes listed here are given a Unicode
 * character; every other code, and every code of the other fonts, keeps its private-use value:
 * Word writes Symbol's alpha as U+F061 and its sans-serif registered sign (E2) as U+F0E2, not as
 * the equivalents `text/symbol-fonts.ts` gives a renderer. Numbers only. DOM-free.
 */
import { normaliseFamily } from '../../text/symbol-font-names';

/** Each font's codes (the byte of U+F0xx), each followed by the Unicode code Word gives it. */
const WORD_PDF_UNICODE: Readonly<Record<string, readonly number[]>> = {
	symbol: [
		0x28, 0x28, 0x29, 0x29, 0x2b, 0x2b, 0x2d, 0x2212, 0x3d, 0x3d, 0x5e, 0x22a5, 0xae, 0x2192, 0xb7,
		0x2022, 0xbe, 0x23af, 0xd3, 0xa9, 0xe3, 0xa9,
	],
	wingdings: [
		0x4a, 0x263a, 0x6c, 0x26ab, 0x6e, 0x25fc, 0x71, 0x2751, 0x73, 0x2b27, 0x74, 0x29eb, 0x75,
		0x25c6, 0x76, 0x2756, 0xa7, 0x25aa, 0xd8, 0x27a2, 0xe0, 0x2192, 0xe8, 0x2794, 0xfc, 0x2713,
	],
};

/**
 * The code Word's ToUnicode map gives `code` of the symbol-encoded font `family`: a byte from 0x21
 * to 0xFF or its private-use form U+F021..U+F0FF.
 */
export function wordPdfSymbolUnicode(family: string, code: number): number {
	const byte = code >= 0xf000 ? code - 0xf000 : code;
	const pairs = WORD_PDF_UNICODE[normaliseFamily(family)] ?? [];
	for (let at = 0; at < pairs.length; at += 2) if (pairs[at] === byte) return pairs[at + 1]!;
	return 0xf000 + byte;
}
