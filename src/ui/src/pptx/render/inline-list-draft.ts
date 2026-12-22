/**
 * Between the model and the rich draft of an open list editor: the element as the draft has it, and
 * the draft as a format leaves it. Besides the runs both hold the element's list of indents, which
 * goes by the place of a paragraph and so has to follow the paragraphs typed since.
 *
 * @module render/inline-list-draft
 */
import type { PptxElement, PptxTextProperties } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import type { InlineTextEditSnapshot } from './inline-list-types';
import { remapParagraphIndents } from './remap-text-indents';

/** The indents of a draft, to write along with its text; empty when it has none. */
export function draftIndents(
	draft: InlineTextEditSnapshot | undefined,
): Pick<PptxTextProperties, 'paragraphIndents'> {
	return draft?.paragraphIndents ? { paragraphIndents: draft.paragraphIndents } : {};
}

/** `element` with the text of `draft`, for a format to start from. */
export function elementWithDraft<E extends PptxElement>(
	element: E,
	draft: InlineTextEditSnapshot,
): E {
	const indents = hasTextProperties(element) ? element.paragraphIndents : undefined;
	const paragraphIndents =
		draft.paragraphIndents ??
		(indents && hasTextProperties(element)
			? remapParagraphIndents(draft.text, element.textSegments, indents, draft.textSegments)
			: undefined);
	return {
		...element,
		text: draft.text,
		textSegments: draft.textSegments,
		...(paragraphIndents ? { paragraphIndents } : {}),
	};
}

/** `draft` with the runs, body style and indents that `patch`, a format of it, gives. */
export function formattedDraft(
	draft: InlineTextEditSnapshot,
	patch: Partial<PptxElement>,
): InlineTextEditSnapshot {
	const { textSegments, textStyle, paragraphIndents } = patch as PptxTextProperties;
	return {
		...draft,
		...(textSegments ? { textSegments } : {}),
		...(textStyle ? { textStyle } : {}),
		...(paragraphIndents ? { paragraphIndents } : {}),
	};
}
