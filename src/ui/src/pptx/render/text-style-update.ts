/**
 * The one text-style update every binding applies from the ribbon, the
 * inspector and the inline editor's keyboard shortcuts.
 *
 * With an inline selection the run-level half of `updates` is scoped to the
 * selected characters (`applyStyleToSelectedSegments`), a paragraph property
 * (alignment, direction, indent, spacing) to the selected paragraphs or the one
 * that holds the caret, while the body-level half (`text-style-scope.ts`)
 * still reaches `element.textStyle`; the decoration flags the edit touched are
 * then reconciled so the body's CSS decoration agrees with the runs. Without a
 * selection or caret the whole update goes to the body and to every run.
 */

import type { PptxElement, PptxElementWithText, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import { textRunsStylePatch } from 'ooxml-core/pptx/editor/render/text-runs-style-patch';

import { mergeTextStyleUpdate } from './font-family-update';
import type { InlineTextSelection } from './inline-selection-utils';
import { applyStyleToSelectedSegments } from './inline-selection-utils';
import { withSteppedIndents } from './paragraph-indent-step';
import type { TextDecorationFlag } from './selection-format-state';
import { TEXT_DECORATION_FLAGS } from './selection-format-state';
import { restoreParagraphMetadata } from './text-list-style-update';
import type { ParagraphRange } from './text-style-scope';
import {
	applyToSelectedParagraphs,
	coversEveryParagraph,
	overrideParagraphIndents,
	overrideParagraphProperties,
	overrideSelectedParagraphIndents,
	reconcileDecorationFlags,
	splitParagraphUpdate,
	splitTextStyleUpdate,
	withExclusiveLineSpacing,
} from './text-style-scope';

/** What a text-style update hands back to the binding. */
export interface TextStyleUpdateResult {
	/** The element patch to apply through the binding's update-element operation. */
	patch: Partial<PptxElement>;
	/** The selection remapped onto the new segments; `null` when there was none. */
	newSelection: InlineTextSelection | null;
}

/**
 * Build the element patch for `updates`.
 *
 * @param selection - The active inline text selection, or `null` for a
 *   whole-element edit.
 * @param segments - A fresher copy of the element's segments (a live inline
 *   edit whose text is not yet on the model); defaults to the element's own.
 * @param paragraphs - The paragraphs a paragraph property reaches: those of
 *   `selection` by default. Pass the caret's paragraph when nothing is selected.
 */
export function applyTextStyleUpdate(
	element: PptxElement,
	updates: Partial<TextStyle>,
	selection: InlineTextSelection | null,
	segments?: readonly TextSegment[],
	paragraphs: ParagraphRange | undefined = selection
		? { first: selection.startSegIdx, last: selection.endSegIdx }
		: undefined,
): TextStyleUpdateResult {
	if (!hasTextProperties(element)) {
		return { patch: {}, newSelection: null };
	}
	const current = segments ?? element.textSegments;
	const result = buildTextStyleUpdate(element, updates, selection, current, paragraphs);
	const edited = { ...element, textSegments: current } as PptxElement;
	return { ...result, patch: withSteppedIndents(edited, updates, paragraphs, result.patch) };
}

function buildTextStyleUpdate(
	element: PptxElement & PptxElementWithText,
	updates: Partial<TextStyle>,
	selection: InlineTextSelection | null,
	current: readonly TextSegment[] | undefined,
	paragraphs: ParagraphRange | undefined,
): TextStyleUpdateResult {
	const exclusive = withExclusiveLineSpacing(updates);
	const { paragraph, rest } = splitParagraphUpdate(exclusive);

	if (paragraphs && current?.length && Object.keys(paragraph).length > 0) {
		return applyParagraphsThenRest(element, current, paragraph, rest, selection, paragraphs);
	}

	if (selection && current && current.length > 0) {
		const { body, run } = splitTextStyleUpdate(exclusive);
		let textStyle: TextStyle = mergeTextStyleUpdate(element.textStyle, body);
		let textSegments: TextSegment[] = [...current];
		let newSelection = selection;
		if (Object.keys(run).length > 0) {
			const styled = applyStyleToSelectedSegments(textSegments, selection, run, element.textStyle);
			// A run split at the start of a paragraph leaves the paragraph's own properties behind.
			textSegments = restoreParagraphMetadata(textSegments, styled.newSegments);
			newSelection = styled.newSelection;
		}
		const touched = TEXT_DECORATION_FLAGS.filter((flag): flag is TextDecorationFlag => flag in run);
		if (touched.length > 0) {
			const reconciled = reconcileDecorationFlags(textSegments, textStyle, touched);
			textStyle = reconciled.textStyle;
			textSegments = reconciled.textSegments;
		}
		return {
			patch: { textStyle, textSegments } as Partial<PptxElement>,
			newSelection,
		};
	}

	const wholeText = textRunsStylePatch(
		{
			...element,
			textSegments:
				current &&
				overrideParagraphProperties(
					current,
					exclusive,
					element.textStyle?.inheritedParagraphSpacing,
				),
		} as PptxElement,
		exclusive,
	);
	return {
		patch: {
			...wholeText,
			...overrideParagraphIndents(element, exclusive),
		} as Partial<PptxElement>,
		newSelection: null,
	};
}

/** The paragraph half of an update on `range`, then the other half as if it came alone. */
function applyParagraphsThenRest(
	element: PptxElement & PptxElementWithText,
	current: readonly TextSegment[],
	paragraph: Partial<TextStyle>,
	rest: Partial<TextStyle>,
	selection: InlineTextSelection | null,
	range: ParagraphRange,
): TextStyleUpdateResult {
	// A format of every paragraph is one of the box, which paragraphs added later then follow.
	const patch: Partial<PptxElement> = coversEveryParagraph(current, range)
		? applyBoxParagraphs(element, current, paragraph)
		: ({
				textStyle: element.textStyle ?? {},
				textSegments: applyToSelectedParagraphs(
					current,
					range.first,
					range.last,
					paragraph,
					element.textStyle,
				),
				...overrideSelectedParagraphIndents(element, current, range.first, range.last, paragraph),
			} as Partial<PptxElement>);
	if (Object.keys(rest).length === 0) {
		return { patch, newSelection: selection };
	}
	const next = applyTextStyleUpdate({ ...element, ...patch } as PptxElement, rest, selection);
	return { patch: { ...patch, ...next.patch }, newSelection: next.newSelection };
}

/** A paragraph update of the whole box. Of its properties, a run carries only `a:pPr/@algn` and `@rtl`. */
function applyBoxParagraphs(
	element: PptxElement & PptxElementWithText,
	current: readonly TextSegment[],
	paragraph: Partial<TextStyle>,
): Partial<PptxElement> {
	const { body, run } = splitTextStyleUpdate(paragraph);
	const inherited = element.textStyle?.inheritedParagraphSpacing;
	return {
		...textRunsStylePatch(
			{
				...element,
				textStyle: mergeTextStyleUpdate(element.textStyle, body),
				textSegments: overrideParagraphProperties(current, paragraph, inherited),
			} as PptxElement,
			run,
		),
		...overrideParagraphIndents(element, paragraph),
	} as Partial<PptxElement>;
}
