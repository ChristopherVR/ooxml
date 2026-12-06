// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from '../model';

/**
 * CSS for Word's toggle text effects, after Word 16's PDF output: outline strokes hollow letters
 * (filled white when the text also has a shadow), the shadow is a #C0C0C0 copy a 24th of the font
 * size right and down, emboss draws a black copy 0.96 pt up and left of the text and a #999999 one
 * as far down and right, and engrave mirrors it. Emboss and engrave win over a shadow.
 */
export function textEffectStyle(
	run: Pick<TextRun, 'outline' | 'shadow' | 'emboss' | 'imprint'>,
): string {
	const css: string[] = [];
	if (run.outline)
		css.push(
			`-webkit-text-stroke:0.6px currentColor;-webkit-text-fill-color:${run.shadow ? '#ffffff' : 'transparent'}`,
		);
	if (run.emboss) css.push('text-shadow:-1.28px -1.28px 0 #000000,1.28px 1.28px 0 #999999');
	else if (run.imprint) css.push('text-shadow:1.28px 1.28px 0 #000000,-1.28px -1.28px 0 #999999');
	else if (run.shadow) css.push('text-shadow:0.0417em 0.0417em 0 #c0c0c0');
	return css.join(';');
}
