/**
 * Normal text (`m:nor`) inside an equation. Such a run is ordinary text, not mathematics: it is
 * drawn in the font of the document (the run's `w:rFonts`, else what the equation inherits) while
 * everything else keeps the math font. The document side supplies the fonts; the math area knows
 * no themes and no styles.
 */
import type { MathStyle } from './omml-box';
import { child } from './omml-mathml-helpers';
import type { OmmlNode } from './omml-node';

/** A font normal text is drawn in. */
export interface MathTextFace {
	/** The CSS font list it is painted with. */
	css: string;
	/** Advance of `text` in pixels; without it the width is estimated as for the math font. */
	widthOf?(text: string, font: { sizePx: number; bold: boolean; italic: boolean }): number;
}

export interface MathTextFont {
	/**
	 * The font of `char` in a run that sets these `w:rFonts` attributes (`@_ascii` ...; empty when
	 * it sets none). Undefined for the math font.
	 */
	faceOf(char: string, own: OmmlNode): MathTextFace | undefined;
}

/** The fonts of one normal-text run by character, or undefined where every run is mathematics. */
export function runTextFace(
	style: MathStyle,
	wordPr: OmmlNode,
): ((char: string) => MathTextFace | undefined) | undefined {
	const { text } = style;
	if (!text) return undefined;
	const own = child(wordPr, 'w:rFonts');
	return (char) => text.faceOf(char, own);
}
