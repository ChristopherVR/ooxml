import type { TextSegment } from '../core/types/text';
import { powerPointSmallCapsRuns, powerPointSmallCapsScale } from '../../text/small-caps';

/**
 * The text segments with `a:rPr/@cap` drawn as PowerPoint draws it, as the screen renderer does:
 * All caps in capitals, and a Small caps run cut into pieces whose lowercase letters are capitals
 * at 0.8 of the run's size (`powerPointSmallCapsRuns`), the rest at full size. `bodySize` is the
 * size a segment that names none inherits.
 */
export function svgCapsSegments(segments: readonly TextSegment[], bodySize: number): TextSegment[] {
	return segments.flatMap((segment) => {
		const caps = segment.style?.textCaps;
		if (caps === 'all') return [{ ...segment, text: segment.text.toUpperCase() }];
		if (caps !== 'small' || segment.isParagraphBreak || !segment.text) return [segment];
		const size = segment.style.fontSize ?? bodySize;
		const scale = powerPointSmallCapsScale(segment.style.baseline);
		return powerPointSmallCapsRuns(segment.text, size).map((run) => ({
			...segment,
			text: run.text,
			style: { ...segment.style, fontSize: run.small ? size * scale : size },
		}));
	});
}
