import type { TextSegment } from '../core/types/text';
import { bulletMarkerFontSize } from '../editor/render/bullet-marker-size';

/** Whether `segment` is the marker the loader writes in front of a bulleted paragraph. */
function isMarker(segment: TextSegment): boolean {
	const bullet = segment.bulletInfo;
	return Boolean(
		bullet &&
		!bullet.none &&
		(bullet.char || bullet.autoNumType) &&
		segment.text.trim() &&
		!segment.isParagraphBreak,
	);
}

/** The first run of text after the marker at `index`, which the bullet follows. */
function followedRun(segments: readonly TextSegment[], index: number): TextSegment | undefined {
	for (let next = index + 1; next < segments.length; next++) {
		const segment = segments[next]!;
		if (segment.isParagraphBreak) return undefined;
		if (segment.text.trim()) return segment;
	}
	return undefined;
}

/**
 * The text segments with each bullet marker carrying the bullet's own size, colour and typeface,
 * as the screen paints it (`buildBulletMarkerStyle` in `ooxml-ui/pptx`, through the same
 * `bulletMarkerFontSize`): `a:buSzPts` or `a:buSzPct` of the first run's size, `a:buClr` (or the
 * first run's colour for `a:buClrTx` and when none is authored) and `a:buFont` (or the first run's
 * typeface for `a:buFontTx` and when none is authored). Other segments are returned untouched.
 */
export function svgBulletSegments(segments: readonly TextSegment[]): TextSegment[] {
	return segments.map((segment, index) => {
		const bullet = segment.bulletInfo;
		if (!bullet || !isMarker(segment)) return segment;
		const run = followedRun(segments, index);
		const style = { ...segment.style };
		const size = bulletMarkerFontSize(bullet, run?.style.fontSize ?? style.fontSize);
		if (size !== undefined) style.fontSize = size;
		const color = bullet.colorInherit ? undefined : bullet.color;
		if (color ?? run?.style.color) style.color = color ?? run?.style.color;
		const family = bullet.fontInherit ? undefined : bullet.fontFamily;
		if (family ?? run?.style.fontFamily) style.fontFamily = family ?? run?.style.fontFamily;
		return { ...segment, style };
	});
}
