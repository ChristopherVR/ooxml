// The glyphs of an Arabic run in one font, in reading order: each letter in its joined form, from
// the font's OpenType features (`isol`, `init`, `medi`, `fina`, then `rlig` and `liga`) or, where
// it has none for the letter, from the presentation forms in its character map. Marks keep the
// place their glyph gives them (mark positioning tables are not read).

import { arabicPresentationForm, lamAlefForm, type ArabicForm } from '../arabic-joining';
import { featureGlyph, scriptLigature, type FontGlyphCluster } from './glyph-substitution';
import type { TrueTypeFont } from './parse';

const SCRIPT = 'arab';
const LAM = 0x644;

/** One glyph per character of `chars`, or per ligature, standing for the characters it draws. */
export function arabicGlyphs(
	font: TrueTypeFont,
	chars: readonly string[],
	forms: readonly (ArabicForm | undefined)[],
	glyphOf: (code: number) => number = (code) => font.glyphFor(code),
): FontGlyphCluster[] {
	const clusters = chars.map((char, index): FontGlyphCluster => {
		const code = char.codePointAt(0)!;
		const glyph = glyphOf(code);
		const form = forms[index];
		if (!form) return { glyph, text: char };
		const shaped = featureGlyph(font, glyph, form, SCRIPT);
		if (shaped) return { glyph: shaped, text: char };
		const stand = form === 'isol' ? undefined : arabicPresentationForm(code, form);
		return { glyph: (stand && font.glyphFor(stand)) || glyph, text: char };
	});
	const out: FontGlyphCluster[] = [];
	for (let index = 0; index < clusters.length; index++) {
		const form = forms[index];
		let found = form ? scriptLigature(font, clusters, index, SCRIPT) : undefined;
		if (!found && (form === 'init' || form === 'medi') && chars[index]!.codePointAt(0) === LAM) {
			const ligature = lamAlefForm(chars[index + 1]?.codePointAt(0) ?? 0, form === 'medi');
			const glyph = ligature ? font.glyphFor(ligature) : 0;
			if (glyph) found = { glyph, length: 2 };
		}
		if (!found) {
			out.push(clusters[index]!);
			continue;
		}
		out.push({ glyph: found.glyph, text: chars.slice(index, index + found.length).join('') });
		index += found.length - 1;
	}
	return out;
}
