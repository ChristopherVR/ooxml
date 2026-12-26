import {
	getInlineEditorSelectionResult,
	readEditableText,
	remapTextToSegments,
	setSelectionBullets,
	steppedParagraphIndent,
	textStylePatch,
	toggleSelectionBullets,
	wholeTextStylePatch,
} from 'ooxml-ui/pptx';
import type { InlineTextEditSnapshot, ListStyleUpdateOptions } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { hasTextProperties } from 'pptx-viewer-core';

/**
 * Paragraph-level patch builders for the Home tab's Paragraph group:
 * bullet/numbered list, indent, alignment, and line spacing.
 * Lists author semantic paragraph bullets; other formatting uses the element
 * `textStyle` base, matching `editor-format-mutations.ts`.
 */

/** Indent step (px) applied per increase/decrease-indent click. */
const INDENT_STEP_PX = 24;

/**
 * Toggle the paragraph list type between the given kind and `'none'`.
 * `options.listConversionScope` sets how far a bare caret reaches (the host
 * `listConversionScope` prop; unset keeps PowerPoint's single paragraph).
 * `mixed`: only some selected elements have the list, so it goes on.
 */
export function toggleListTypePatch(
	el: PptxElement,
	kind: 'bullet' | 'numbered',
	snapshot?: InlineTextEditSnapshot,
	options?: ListStyleUpdateOptions,
	mixed = false,
): Partial<PptxElement> {
	if (!hasTextProperties(el)) {
		return {};
	}
	const surface =
		typeof document === 'undefined'
			? null
			: document.querySelector<HTMLElement>('[data-inline-editor]');
	const liveText = snapshot?.text ?? (surface ? readEditableText(surface) : undefined);
	const current =
		liveText === undefined
			? el
			: {
					...el,
					text: liveText,
					textSegments:
						snapshot?.textSegments ?? remapTextToSegments(liveText, el.textSegments, el.textStyle),
				};
	const result = getInlineEditorSelectionResult(current.textSegments, { preserveCaret: true });
	if (result.kind !== 'supported' || (result.snapshot && result.snapshot.elementId !== el.id)) {
		return {};
	}
	const { patch } = (mixed ? setSelectionBullets : toggleSelectionBullets)(
		current,
		kind,
		result.selection,
		result.snapshot?.textSegments,
		options,
	);
	return liveText === undefined ? patch : { text: liveText, ...patch };
}

/** Increase or decrease the paragraph left margin by one indent step. */
export function adjustIndentPatch(el: PptxElement, delta: 1 | -1): Partial<PptxElement> {
	return textStylePatch(el, steppedParagraphIndent(el, delta * INDENT_STEP_PX));
}

/** Set the paragraph alignment, on every run too: a run carries its paragraph's alignment. */
export function setAlignPatch(el: PptxElement, align: TextStyle['align']): Partial<PptxElement> {
	return wholeTextStylePatch(el, { align });
}

/** Set the line spacing multiplier (e.g. 1.15 = 115%). */
export function setLineSpacingPatch(el: PptxElement, lineSpacing: number): Partial<PptxElement> {
	return textStylePatch(el, { lineSpacing });
}
