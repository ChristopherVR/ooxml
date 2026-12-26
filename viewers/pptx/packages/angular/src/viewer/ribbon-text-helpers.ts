import {
	buildInlineListStylePatch,
	caseRewrite,
	deferWhileComposing,
	describeTextRewrite,
	draftIndents,
	elementAtLiveSelection,
	elementWithDraft,
	formattedDraft,
	getInlineEditorSelectionResult,
	listRewrite,
	liveTextFormatPatch,
	planTextPatchFanOut,
	readEditableText,
	setElementBullets,
	slideSpaceElement,
	transformInlineListCase,
} from 'ooxml-ui/pptx';
import type {
	ElementBulletPatch,
	InlineTextEditSnapshot,
	InlineTextFormatProperty,
	ListStyleUpdateOptions,
} from 'ooxml-ui/pptx';
import { INLINE_EDITOR_SELECTOR } from 'ooxml-ui/pptx/render/context-menu-target';
import { wholeTextStylePatch } from 'ooxml-ui/pptx/render/inspector-helpers';
import { remapTextToSegments } from 'ooxml-ui/pptx/render/remap-text';
import type { ChangeCaseMode } from 'ooxml-ui/pptx/render/text-case-transform';
import { transformTextCase } from 'ooxml-ui/pptx/render/text-case-transform';
/**
 * ribbon-text-helpers.ts: shared text-style helpers for the ribbon's Font and
 * Paragraph control groups (split out of {@link RibbonComponent} so both the
 * {@link RibbonFontControlsComponent} and {@link RibbonParagraphControlsComponent}
 * mutate the selection's `textStyle` through the same code path).
 */
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';

import type { EditorStateService } from './editor-state.service';

/**
 * The live (uncommitted) plain text of the open inline editor
 * (`[data-inline-editor]`), or `undefined` when none is open. The editor is
 * UNCONTROLLED (see `slide-canvas.component.ts`): typing changes its own DOM
 * and only publishes to collaboration broadcast on input, never the model, so
 * `element.textSegments`/`.text` can be stale relative to what is on screen
 * for the whole edit session, not just mid-keystroke.
 */
function currentInlineEditorText(): string | undefined {
	if (typeof document === 'undefined') {
		return undefined;
	}
	const editor = document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	return editor ? readEditableText(editor) : undefined;
}

/** The selection's text style, or null when the element carries no text props. */
export function textStyleOf(el: PptxElement | null): TextStyle | null {
	return el && hasTextProperties(el) ? (el.textStyle ?? null) : null;
}

/** {@link textStyleOf} for a toggle or a size step: of the text selected in the open editor, if any. */
export function selectedTextStyleOf(el: PptxElement | null): TextStyle | null {
	return textStyleOf(el && elementAtLiveSelection(el));
}

/** The change that flips `property` on the text selected in the open editor, else on the first run. */
export function toggledTextFlag(
	el: PptxElement,
	property: InlineTextFormatProperty,
): Partial<TextStyle> {
	const styled = elementAtLiveSelection(el);
	const run = hasTextProperties(styled) ? styled.textSegments?.[0]?.style : undefined;
	return { [property]: !(run?.[property] ?? textStyleOf(styled)?.[property]) };
}

/** Whether the given element can take text formatting. */
export function isTextElement(el: PptxElement | null): boolean {
	return el !== null && hasTextProperties(el);
}

/**
 * Merge `patch` into the selection's text style and commit via the editor.
 * `options.listConversionScope` decides how far a bare caret's list switch
 * reaches (default `'paragraph'`; see `ListConversionScopeService`).
 */
export function formatInlineListStyle(
	el: PptxElement,
	patch: Partial<TextStyle>,
	draft: InlineTextEditSnapshot,
	formatSnapshot: (snapshot: InlineTextEditSnapshot) => boolean,
	options?: ListStyleUpdateOptions,
): (ElementBulletPatch & { text: string }) | undefined {
	if (!hasTextProperties(el) || draft.elementId !== el.id || !draft.textSegments) {
		return undefined;
	}
	const selection = getInlineEditorSelectionResult(draft.textSegments, {
		preserveCaret: patch.listType !== undefined,
	});
	if (selection.kind !== 'supported') {
		return undefined;
	}
	const changes = buildInlineListStylePatch(
		elementWithDraft(el, draft),
		patch,
		selection.selection,
		options,
	);
	if (!changes?.textSegments || !formatSnapshot(formattedDraft(draft, changes))) {
		return undefined;
	}
	return { text: draft.text, ...changes };
}

/** `el` as the model holds it now: a held format runs later, and another may have run before it. */
export function elementInModel(
	editor: EditorStateService,
	slideIndex: number,
	el: PptxElement,
): PptxElement {
	return findInModel(editor, slideIndex, el.id) ?? el;
}

function findInModel(
	editor: EditorStateService,
	slideIndex: number,
	id: string,
): PptxElement | undefined {
	const slide = editor.slides()[slideIndex];
	return (
		slide &&
		(slideSpaceElement(slide.elements, id) ??
			editor.templateElementsBySlideId()[slide.id]?.find((other) => other.id === id))
	);
}

/** Write a text command's `patch` of `el` and what it does to the rest of the selection at once. */
export function updateTextSelection(
	editor: EditorStateService,
	slideIndex: number,
	el: PptxElement,
	patch: Partial<PptxElement>,
	plan = planTextPatchFanOut,
): void {
	const selection = editor
		.selectedIds()
		.flatMap((id) => (id === el.id ? el : (findInModel(editor, slideIndex, id) ?? [])));
	const others = plan(el, patch, selection);
	if (others.length === 0) {
		editor.updateElement(slideIndex, el.id, patch);
		return;
	}
	editor.updateElements(slideIndex, [{ id: el.id, patch }, ...others]);
}

export function patchTextStyle(
	editor: EditorStateService,
	slideIndex: number,
	el: PptxElement | null,
	patch: Partial<TextStyle>,
	readSnapshot?: InlineTextEditSnapshot | (() => InlineTextEditSnapshot | undefined),
	formatSnapshot?: (snapshot: InlineTextEditSnapshot) => boolean,
	options?: ListStyleUpdateOptions,
): void {
	if (!el || !hasTextProperties(el)) {
		return;
	}
	const again = () => {
		const current = elementInModel(editor, slideIndex, el);
		patchTextStyle(editor, slideIndex, current, patch, readSnapshot, formatSnapshot, options);
	};
	if (deferWhileComposing(() => editor.selectedIds()[0], again)) {
		return;
	}
	// A held format reads the draft again: the one from the composition is not whole.
	const snapshot = typeof readSnapshot === 'function' ? readSnapshot() : readSnapshot;
	const { listType, ...stylePatch } = patch;
	const draft = snapshot?.elementId === el.id && snapshot.textSegments ? snapshot : undefined;
	if (snapshot && formatSnapshot && !draft) {
		return;
	}
	if (draft && formatSnapshot) {
		const changes = formatInlineListStyle(el, patch, draft, formatSnapshot, options);
		if (changes) {
			editor.updateElement(slideIndex, el.id, changes);
		}
		return;
	}
	if (listType !== undefined) {
		const liveText = draft?.text ?? currentInlineEditorText();
		const base =
			liveText === undefined
				? el
				: {
						...el,
						text: liveText,
						textSegments:
							draft?.textSegments ??
							(el.textSegments
								? remapTextToSegments(liveText, el.textSegments, el.textStyle)
								: undefined),
					};
		const listed = { ...base, ...setElementBullets(base, listType) };
		if (!hasTextProperties(listed)) {
			return;
		}
		const changes: Partial<PptxElement> = {
			...(liveText !== undefined ? { text: liveText } : {}),
			textSegments: listed.textSegments,
			...wholeTextStylePatch(listed, stylePatch),
		};
		updateTextSelection(editor, slideIndex, el, describeTextRewrite(changes, listRewrite(patch)));
		return;
	}
	// The text in the open editor, and only its selected part, not the text in the model.
	const live = liveTextFormatPatch(el, wholeTextStylePatch(el, patch), draft);
	// Empty when the paragraphs it was for are gone.
	if (Object.keys(live).length > 0) {
		updateTextSelection(editor, slideIndex, el, live);
	}
}

/**
 * Rewrite the selection's text characters (ribbon Aa "Change Case" dropdown).
 * Unlike {@link patchTextStyle}, this mutates content, not style.
 */
export function transformSelectedTextCase(
	editor: EditorStateService,
	slideIndex: number,
	el: PptxElement | null,
	mode: ChangeCaseMode,
	snapshot?: InlineTextEditSnapshot,
	endSession?: () => void,
): void {
	if (!el || !hasTextProperties(el)) {
		return;
	}
	// Reconcile against the live inline-editor text first (same remap the
	// commit path uses): case-transforming a stale snapshot leaves whatever the
	// user typed since untransformed once the edit session commits. See
	// `currentInlineEditorText`.
	const draft = snapshot?.elementId === el.id && snapshot.textSegments ? snapshot : undefined;
	if (snapshot && endSession) {
		if (!draft) {
			return;
		}
		const next = transformInlineListCase(draft, null, mode);
		if (next === draft) {
			return;
		}
		endSession();
		editor.updateElement(slideIndex, el.id, {
			text: next.text,
			textSegments: next.textSegments,
			...draftIndents(next),
		});
		return;
	}
	const liveText = draft?.text ?? currentInlineEditorText();
	const baseSegments =
		draft?.textSegments ??
		(liveText !== undefined && el.textSegments
			? remapTextToSegments(liveText, el.textSegments, el.textStyle)
			: el.textSegments);
	const baseText = liveText ?? el.text;

	const updates: Partial<PptxElement> = {};
	if (baseSegments && baseSegments.length > 0) {
		(updates as { textSegments?: unknown }).textSegments = baseSegments.map((s) =>
			s.isParagraphBreak || s.text === '\n' ? s : { ...s, text: transformTextCase(s.text, mode) },
		);
	}
	if (typeof baseText === 'string') {
		(updates as { text?: string }).text = transformTextCase(baseText, mode);
	}
	updateTextSelection(editor, slideIndex, el, describeTextRewrite(updates, caseRewrite(mode)));
}
