import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import type { ElementBulletPatch } from './bullet-toggle';
import { isBulletMarkerSegment } from './bullet-toggle';
import type { InlineTextSelection } from './inline-selection-utils';
import type { ListStyleUpdateOptions } from './text-list-style-update';
import { applyListStyleUpdate, restoreParagraphMetadata } from './text-list-style-update';
import { overrideParagraphProperties, withExclusiveLineSpacing } from './text-style-scope';
import { applyTextStyleUpdate } from './text-style-update';
import { updateTextSegmentStyle } from './update-text-segment-style';

/** Format the current rich draft. The caller must reconcile its live DOM before committing. */
export function buildInlineListStylePatch(
	element: PptxElement,
	updates: Partial<TextStyle>,
	selection: InlineTextSelection | null,
	options?: ListStyleUpdateOptions,
): ElementBulletPatch | undefined {
	if (!hasTextProperties(element) || !element.textSegments) {
		return undefined;
	}
	if (updates.listType !== undefined) {
		const patch = applyListStyleUpdate(element, updates, selection, options).patch;
		return {
			...('textStyle' in patch ? { textStyle: patch.textStyle } : {}),
			...('textSegments' in patch ? { textSegments: patch.textSegments } : {}),
		};
	}
	if (selection) {
		const { patch } = applyTextStyleUpdate(element, updates, selection);
		return {
			...('textStyle' in patch ? { textStyle: patch.textStyle } : {}),
			textSegments: restoreParagraphMetadata(
				element.textSegments,
				('textSegments' in patch ? patch.textSegments : undefined) ?? element.textSegments,
			),
		};
	}
	const exclusive = withExclusiveLineSpacing(updates);
	return {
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
