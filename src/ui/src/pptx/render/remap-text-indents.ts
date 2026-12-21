/**
 * Carry `PptxTextProperties.paragraphIndents` through an inline-edit commit.
 *
 * The renderer indexes that array by paragraph position, so after a paragraph
 * is split, inserted or deleted every later entry would apply to the wrong
 * paragraph. The same content-based pairing `remapTextToSegments` uses for
 * paragraph metadata decides which original entry each edited paragraph keeps.
 */
import type { TextSegment } from 'ooxml-core/pptx';

import type { ParagraphIndent } from './bullet-list';
import { mapEditedParagraphs, splitOriginalParagraphs } from './remap-text-paragraph-match';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';

export type { ParagraphIndent } from './bullet-list';

/**
 * One indent entry per edited paragraph: a matched paragraph keeps the entry
 * of the original it was edited from; an inserted or split-off paragraph
 * inherits the entry of the paragraph it continues (its donor). Returns
 * `originalIndents` unchanged when there is nothing to remap. `editedSegments`, the edited text as
 * runs, tells the soft line breaks from the paragraph breaks; without it every line is a paragraph.
 */
export function remapParagraphIndents(
	newText: string,
	originalSegments: readonly TextSegment[] | undefined,
	originalIndents: readonly ParagraphIndent[] | undefined,
	editedSegments: readonly TextSegment[] = [],
): ParagraphIndent[] | undefined {
	if (!originalIndents || originalIndents.length === 0) {
		return originalIndents ? [...originalIndents] : undefined;
	}
	if (!originalSegments || originalSegments.length === 0) {
		return [...originalIndents];
	}
	const originals = splitOriginalParagraphs(originalSegments);
	const mappings = mapEditedParagraphs(newText.split('\n'), originals);
	const softBreaks = new Set(softBreakLines(editedSegments));
	const originalSoftBreaks = softBreakLines(originalSegments);
	return mappings
		.filter((_mapping, line) => !softBreaks.has(line))
		.map((mapping) => {
			const source = mapping.kind === 'matched' ? mapping.original : mapping.donor;
			const paragraph = source - originalSoftBreaks.filter((line) => line <= source).length;
			return originalIndents[paragraph] ?? {};
		});
}

/** The lines of the text that go on a paragraph, after a soft break (`a:br`). */
function softBreakLines(segments: readonly TextSegment[]): number[] {
	return segments
		.filter((segment) => segment.isLineBreak || isParagraphSeparatorSegment(segment))
		.flatMap((segment, index) => (isParagraphSeparatorSegment(segment) ? [] : [index + 1]));
}
