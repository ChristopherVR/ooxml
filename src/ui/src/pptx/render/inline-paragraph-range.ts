/**
 * Which paragraphs the caret or selection of the open inline editor touches: what a paragraph
 * format (alignment, direction, indent, spacing) chosen during the edit changes.
 *
 * @module render/inline-paragraph-range
 */
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';

import { isBulletMarkerSegment } from './bullet-toggle';
import { getActiveInlineListSelection } from './inline-list-controller';
import type { ParagraphRange } from './text-style-scope';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';

/** How many characters of an editor's text `segment` stands for. */
export function editorTextLength(segment: TextSegment): number {
	if (isBulletMarkerSegment(segment)) {
		return 0;
	}
	return segment.isParagraphBreak || segment.isLineBreak ? 1 : segment.text.length;
}

/**
 * The paragraphs that `start`..`end` of the editor's text touch, as segment indexes. A selection
 * that ends right before a paragraph's first character does not touch that paragraph, unless it is
 * empty.
 */
export function paragraphsInTextRange(
	segments: readonly TextSegment[],
	start: number,
	end: number,
): ParagraphRange | undefined {
	let range: ParagraphRange | undefined;
	let opened = 0;
	let from = 0;
	let position = 0;
	for (let index = 0; index <= segments.length; index++) {
		const segment = segments[index];
		if (segment && !isParagraphSeparatorSegment(segment)) {
			position += editorTextLength(segment);
			continue;
		}
		const reaches = end > from || (end === from && (start === end || from === position));
		const touched = start <= position && reaches;
		if (touched && opened < segments.length) {
			range = { first: range?.first ?? opened, last: Math.min(index, segments.length - 1) };
		}
		opened = index + 1;
		position += 1;
		from = position;
	}
	return range;
}

/** {@link paragraphsInTextRange} for the list editor open on `element`, whose draft it carries. */
export function activeInlineListParagraphs(element: PptxElement): ParagraphRange | undefined {
	const active = getActiveInlineListSelection();
	if (
		active?.kind !== 'supported' ||
		!active.bodyRange ||
		active.snapshot.elementId !== element.id ||
		!('textSegments' in element)
	) {
		return undefined;
	}
	const { start, end } = active.bodyRange;
	return paragraphsInTextRange(element.textSegments ?? [], start, end);
}
