/** Text in drawing order, for the invisible layer (`pdf-svg-text-layer.ts`), its only user. */
import { visualBidiText } from '../../text/bidi';
import { bidiLevels, firstStrongDirection } from '../../text/bidi-levels';
import { visualPieces } from '../../text/bidi-runs';
import { needsBidi, withoutBidiControls } from '../../text/bidi-scan';

/** Characters that PDF/A does not let a font map back to: a byte order mark and noncharacters. */
const UNMAPPED = /[\0\uFEFF\uFFFE\uFFFF]/gu;

/**
 * `source` in the order it is drawn from left to right. Readers take glyphs in that order and put
 * right-to-left words back into reading order themselves.
 */
export function visualText(source: string): string {
	const text = withoutBidiControls(source.replace(UNMAPPED, ''));
	if (!needsBidi(text)) return text;
	const levels = bidiLevels(text, firstStrongDirection(text) ?? 'ltr');
	return visualPieces([{ text, at: 0 }], levels)
		.map((piece) => visualBidiText(piece.text, piece.rtl ? 'rtl' : 'ltr'))
		.join('');
}
