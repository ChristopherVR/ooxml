import { symbolMarkerFallback } from 'ooxml-core/text';
import type { VisioParagraph } from 'ooxml-core/visio';
import { canvasSymbolGlyphProbe } from '../fonts/symbol-glyph-probe';

/**
 * A bullet as this device can show it. Most of Visio's own bullets are Symbol and Wingdings
 * characters; without those fonts they become the same sign in Unicode, in the font of the text.
 */
export function displayableBullet(
	bullet: NonNullable<VisioParagraph['bullet']>,
	textFamily: string,
): { text: string; fontFamily: string } {
	const { text, fontFamily } = bullet.glyph ?? bullet;
	const marker = symbolMarkerFallback(fontFamily, text, canvasSymbolGlyphProbe);
	return marker === undefined || marker === text
		? { text, fontFamily }
		: { text: bullet.glyph ? bullet.text : marker, fontFamily: textFamily };
}
