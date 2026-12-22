import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import type { ElementBulletPatch } from './bullet-toggle';
import { isBulletMarkerSegment } from './bullet-toggle';
import { activeInlineListParagraphs } from './inline-paragraph-range';
import type { InlineTextSelection } from './inline-selection-utils';
import type { ListStyleUpdateOptions } from './text-list-style-update';
import { applyListStyleUpdate } from './text-list-style-update';
import type { ParagraphLevelPatch, ParagraphRange } from './text-style-scope';
import {
	overrideParagraphIndents,
	overrideParagraphProperties,
	splitParagraphUpdate,
	withExclusiveLineSpacing,
} from './text-style-scope';
import { applyTextStyleUpdate } from './text-style-update';
import { updateTextSegmentStyle } from './update-text-segment-style';

/**
 * Format the current rich draft. The caller must reconcile its live DOM before committing.
 * `paragraphs` is where a paragraph property goes: what the caret or selection of the open list
 * editor touches unless given, and every paragraph without one.
 */
export function buildInlineListStylePatch(
	element: PptxElement,
	updates: Partial<TextStyle>,
	selection: InlineTextSelection | null,
	options?: ListStyleUpdateOptions,
	paragraphs: ParagraphRange | undefined = activeInlineListParagraphs(element),
): (ElementBulletPatch & Pick<ParagraphLevelPatch, 'paragraphIndents'>) | undefined {
	if (!hasTextProperties(element) || !element.textSegments) {
		return undefined;
	}
	// The draft's indents go along with its text: their place in the list is that text's.
	const { paragraphIndents } = element;
	const indents = paragraphIndents?.length ? { paragraphIndents } : {};
	if (updates.listType !== undefined) {
		const patch = applyListStyleUpdate(element, updates, selection, options).patch;
		return {
			...indents,
			...('textStyle' in patch ? { textStyle: patch.textStyle } : {}),
			...('textSegments' in patch ? { textSegments: patch.textSegments } : {}),
		};
	}
	if (selection || (paragraphs && Object.keys(splitParagraphUpdate(updates).paragraph).length)) {
		const { patch } = applyTextStyleUpdate(element, updates, selection, undefined, paragraphs);
		return {
			...indents,
			...('textStyle' in patch ? { textStyle: patch.textStyle } : {}),
			...('paragraphIndents' in patch ? { paragraphIndents: patch.paragraphIndents } : {}),
			textSegments:
				('textSegments' in patch ? patch.textSegments : undefined) ?? element.textSegments,
		};
	}
	const exclusive = withExclusiveLineSpacing(updates);
	return {
		...indents,
		...overrideParagraphIndents(element, exclusive),
		textSegments: overrideParagraphProperties(
			element.textSegments,
			exclusive,
			element.textStyle?.inheritedParagraphSpacing,
		).map((segment) =>
			updateTextSegmentStyle(segment, exclusive, {
				updateBodyStyle: !(segment.paragraphInsertionStyle && isBulletMarkerSegment(segment)),
			}),
		),
		textStyle: { ...element.textStyle, ...exclusive },
	};
}
