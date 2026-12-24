/**
 * Carry `PptxTextProperties.paragraphIndents` through an inline-edit commit.
 *
 * The renderer indexes that array by paragraph position, so after a paragraph
 * is split, inserted or deleted every later entry would apply to the wrong
 * paragraph. The same content-based pairing `remapTextToSegments` uses for
 * paragraph metadata decides which original entry each edited paragraph keeps.
 */
import type { PptxElement, PptxTextProperties, TextSegment } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import type { ParagraphIndent } from './bullet-list';
import { remapTextToSegments } from './remap-text';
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

/**
 * What a plain-text edit writes to `element`: the text, its runs and, where paragraphs moved, their
 * indents. `textSegments` are the edited runs when the editor knows them.
 */
export function remapTextBody(
	element: PptxElement,
	text: string,
	textSegments?: TextSegment[],
): { text: string; textSegments: TextSegment[] } & Pick<PptxTextProperties, 'paragraphIndents'> {
	const body: PptxTextProperties = hasTextProperties(element) ? element : {};
	const runs = textSegments ?? remapTextToSegments(text, body.textSegments, body.textStyle);
	const indents = remapParagraphIndents(text, body.textSegments, body.paragraphIndents, runs);
	return { text, textSegments: runs, ...changedIndents(body.paragraphIndents, indents) };
}

/** `next` as a patch of the element's indents; empty when it holds those already. */
export function changedIndents(
	current: readonly ParagraphIndent[] | undefined,
	next: ParagraphIndent[] | undefined,
): Pick<PptxTextProperties, 'paragraphIndents'> {
	const isSame = !next || JSON.stringify(next) === JSON.stringify(current);
	return isSame ? {} : { paragraphIndents: next };
}

/** The lines of the text that go on a paragraph, after a soft break (`a:br`). */
function softBreakLines(segments: readonly TextSegment[]): number[] {
	return segments
		.filter((segment) => segment.isLineBreak || isParagraphSeparatorSegment(segment))
		.flatMap((segment, index) => (isParagraphSeparatorSegment(segment) ? [] : [index + 1]));
}
