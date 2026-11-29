import type { TextSegment, TextStyle } from '../core/types/text';
import { resolveScriptFontSet, segmentByFont } from '../../text';

/**
 * The text segments with each run split by script into the fonts it names for them, as the
 * screen does (`splitRunByScriptFont` in `ooxml-ui/pptx`, through the same `ooxml-core/text`
 * decisions): characters of the symbol range (Dingbats, arrows, private use) draw in the run's
 * `a:sym` face, East Asian ones in `a:ea` and complex scripts in `a:cs`, each falling back to the
 * body's own fields when the run names none. A run naming no such face is returned untouched, and
 * so is a bullet marker, which has its own font.
 */
export function svgScriptSegments(
	segments: readonly TextSegment[],
	body: TextStyle | undefined,
	bodyFamily: string,
): TextSegment[] {
	return segments.flatMap((segment) => {
		if (!segment.text || segment.isParagraphBreak || segment.bulletInfo) return [segment];
		const base = segment.style.fontFamily ?? bodyFamily;
		const pieces = segmentByFont(segment.text, resolveScriptFontSet(segment.style, body, base));
		if (pieces.every((piece) => piece.fontFamily === base)) return [segment];
		return pieces.map((piece) => ({
			...segment,
			text: piece.text,
			style:
				piece.fontFamily === base
					? segment.style
					: { ...segment.style, fontFamily: piece.fontFamily },
		}));
	});
}
