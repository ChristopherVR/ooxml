import type { TextSegment } from '../types/text';

/** Recognize separators from the loader and editor while keeping `a:br` inside its paragraph. */
export function isParagraphSeparatorSegment(segment: TextSegment): boolean {
	return Boolean(segment.isParagraphBreak) || (segment.text === '\n' && !segment.isLineBreak);
}
