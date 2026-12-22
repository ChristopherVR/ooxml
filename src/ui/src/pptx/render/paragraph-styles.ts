/**
 * The paragraph format each paragraph of a text body shows: what it declares, else its place in the
 * element's list of indents, its outline level's spacing, and the body's own style.
 *
 * @module render/paragraph-styles
 */
import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties, resolveParagraphSpacingProperties } from 'ooxml-core/pptx';

import type { ParagraphRange } from './text-style-scope';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';

/** One paragraph of a body: its segment indexes and the style it shows. */
export interface ParagraphStyleEntry extends ParagraphRange {
	/** Its outline level, 0 to 8. */
	level: number;
	style: TextStyle;
}

/** The paragraphs of `element` that `range` touches (every one without it), in order. */
export function paragraphStyleEntries(
	element: PptxElement,
	range?: ParagraphRange,
): ParagraphStyleEntry[] {
	const segments: readonly TextSegment[] = hasTextProperties(element)
		? (element.textSegments ?? [])
		: [];
	if (!hasTextProperties(element) || !segments.length) {
		return [];
	}
	const { textStyle: body, paragraphIndents } = element;
	const entries: ParagraphStyleEntry[] = [];
	let first = 0;
	for (let paragraph = 0; first < segments.length; paragraph++) {
		let last = first;
		while (last < segments.length - 1 && !isParagraphSeparatorSegment(segments[last])) {
			last += 1;
		}
		if (!range || (last >= range.first && first <= range.last)) {
			// An empty paragraph's properties ride the break that ends it.
			const carrier = segments[first];
			const own = carrier.paragraphProperties;
			const indents = paragraphIndents?.[paragraph];
			entries.push({
				first,
				last,
				level: carrier.paragraphLevel ?? 0,
				style: {
					...body,
					...(carrier.style?.align ? { align: carrier.style.align } : {}),
					...(carrier.style?.rtl === undefined ? {} : { rtl: carrier.style.rtl }),
					...(indents
						? { paragraphMarginLeft: indents.marginLeft, paragraphIndent: indents.indent }
						: {}),
					...own,
					// The one kind of line spacing in force replaces the other.
					lineSpacing: undefined,
					lineSpacingExactPt: undefined,
					...resolveParagraphSpacingProperties(own, body, carrier.paragraphLevel),
				},
			});
		}
		first = last + 1;
	}
	return entries;
}

/**
 * Whether paragraphs of `element` look different from its body, so an editor that draws only the
 * body's style would not show them as the slide does.
 */
export function hasOwnParagraphLayout(element: PptxElement): boolean {
	if (!hasTextProperties(element)) {
		return false;
	}
	const { textStyle: body, paragraphIndents } = element;
	const entries = paragraphStyleEntries(element);
	const shown = (style: TextStyle | undefined) => [
		style?.align ?? 'left',
		style?.rtl ?? false,
		style?.lineSpacingExactPt ?? 0,
		style?.lineSpacingExactPt ? 0 : (style?.lineSpacing ?? 1),
	];
	const lines = JSON.stringify(shown(body));
	return entries.some(
		({ level, style }) =>
			level > 0 ||
			JSON.stringify(shown(style)) !== lines ||
			// The body style draws an indent only while there is no list of them.
			(style.paragraphMarginLeft ?? 0) !==
				(paragraphIndents?.length ? 0 : (body?.paragraphMarginLeft ?? 0)) ||
			(style.paragraphIndent ?? 0) !==
				(paragraphIndents?.length ? 0 : (body?.paragraphIndent ?? 0)) ||
			// The gap between paragraphs is always the paragraphs' own.
			(entries.length > 1 && Boolean(style.paragraphSpacingBefore || style.paragraphSpacingAfter)),
	);
}
