/**
 * The characters an embedded face can draw, read from its `cmap` when the package is loaded, so
 * the layout knows which text Word draws in another font. Word embeds subsets ("Embed only the
 * characters used"), renamed `___WRD_EMBED_SUB_nn`, that may miss a character a run still asks
 * the family for: 3054 sets its "▪" bullets in "Noto Sans Symbols", embedded as 1107 Latin code
 * points without U+25AA. DOM-free.
 */
import { deobfuscateFont } from '../opc/font-obfuscation';
import { parseTrueType } from '../text/truetype/parse';

/** The highest code point read: the Basic, Supplementary Multilingual and Ideographic planes. */
const LAST_CODE_POINT = 0x2ffff;

/**
 * The code points the face in `bytes` (an obfuscated `odttf` part) maps, as sorted inclusive
 * `[first, last]` ranges flattened into one array; `undefined` for a face that is not TrueType,
 * cannot be read, or maps its characters through a symbol `cmap` (Symbol, Wingdings), whose codes
 * Word reads its own way.
 */
export function embeddedFaceCoverage(
	bytes: Uint8Array,
	fontKey: string,
): readonly number[] | undefined {
	let font;
	try {
		font = parseTrueType(deobfuscateFont(bytes, fontKey));
	} catch {
		return undefined;
	}
	if (!font || font.symbolEncoded) return undefined;
	const ranges: number[] = [];
	let start = -1;
	for (let code = 0; code <= LAST_CODE_POINT + 1; code++) {
		const mapped = code <= LAST_CODE_POINT && font.glyphFor(code) !== 0;
		if (mapped && start < 0) start = code;
		else if (!mapped && start >= 0) {
			ranges.push(start, code - 1);
			start = -1;
		}
	}
	return ranges;
}
