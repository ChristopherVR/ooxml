import type { TextSegment } from '../core/types/text';
// The text area's entry, which the pptx bundle imports as `ooxml-core/text` (tsup.pptx.config.ts):
// one copy of the symbol tables, shared with the screen renderer in `ooxml-ui`.
import {
	isSymbolEncodedFont,
	symbolMarkerFallback,
	symbolTextFallback,
	withSymbolFallbackFamily,
	type SymbolGlyphProbe,
} from '../../text';

/** Whether `segment` is the marker segment the loader writes for a character bullet. */
function isBulletMarker(segment: TextSegment): boolean {
	const bullet = segment.bulletInfo;
	return Boolean(bullet?.char && !bullet.autoNumType && segment.text.trim() === bullet.char.trim());
}

/** The family of the paragraph's text after the marker at `index`, as the screen picks it. */
function paragraphFamily(segments: readonly TextSegment[], index: number): string | undefined {
	for (const segment of segments.slice(index + 1)) {
		if (segment.isParagraphBreak) return undefined;
		if (!isSymbolEncodedFont(segment.style.fontFamily)) return segment.style.fontFamily;
	}
	return undefined;
}

/**
 * The text segments with symbol-font text (Wingdings bullets, Symbol runs, Webdings) as the
 * screen draws it on a device without the font, through the same `ooxml-core/text` decisions:
 * the Unicode equivalents in a family that names the bundled symbol face. An exported page is
 * printed or opened on devices this code cannot probe, so it assumes the font is missing, as it
 * is everywhere but Windows and macOS. A host that embeds fonts can check the bullet glyph's
 * availability. `bodyFamily` is what a segment naming no font inherits.
 */
export function svgSymbolSegments(
	segments: readonly TextSegment[],
	bodyFamily: string,
	defaultFamily: string,
	hasSymbolGlyph?: SymbolGlyphProbe,
): TextSegment[] {
	const fallback = isSymbolEncodedFont(bodyFamily) ? defaultFamily : bodyFamily;
	return segments.map((segment, index) => {
		const restyled = (text: string, family: string): TextSegment => ({
			...segment,
			text,
			style: { ...segment.style, fontFamily: withSymbolFallbackFamily(family) },
		});
		if (isBulletMarker(segment)) {
			const family = segment.bulletInfo?.fontFamily;
			const marker = symbolMarkerFallback(family, segment.text, hasSymbolGlyph);
			if (marker === undefined) return segment;
			// A marker already in Unicode keeps its own font, as on screen.
			const own = marker === segment.text ? family : undefined;
			return restyled(marker, own ?? paragraphFamily(segments, index) ?? fallback);
		}
		const text = symbolTextFallback(segment.style.fontFamily ?? bodyFamily, segment.text);
		return text === undefined ? segment : restyled(text, fallback);
	});
}
