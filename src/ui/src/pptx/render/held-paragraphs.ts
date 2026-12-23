/**
 * The paragraphs that were being edited when the user went to the Format pane.
 *
 * A click into the pane ends the text edit, and with it the selection. The paragraphs it stood in
 * are held until the user goes back to the slide, so the paragraph fields of the pane go on showing
 * and changing those. They are held as a range of the text: a change of that text, by a co-author
 * or an undo, lets them go.
 *
 * @module render/held-paragraphs
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { INLINE_EDITOR_SELECTOR } from './context-menu-target';
import { readListActivationSelection } from './inline-list-activation';
import { inlineListBodyText } from './inline-list-body';
import { getActiveInlineListSelection } from './inline-list-controller';
import { paragraphsInTextRange } from './inline-paragraph-range';
import { readEditableText } from './inline-text-extract';
import type { ParagraphRange } from './text-style-scope';

/** Fired on the document when the held paragraphs are let go. */
export const HELD_PARAGRAPHS_EVENT = 'pptx-held-paragraphs';

const PANE = '[data-pptx-inspector]';
const SLIDES = '[data-pptx-viewport], [data-pptx-chrome="slides"]';

interface HeldText {
	/** Unknown until the element is first read, for an editor that does not say what it edits. */
	elementId: string | undefined;
	text: string;
	start: number;
	end: number;
}

let held: HeldText | undefined;

/** What the open editor has selected; undefined with none open, or no caret in it. */
function readOpenEditor(): HeldText | undefined {
	const list = getActiveInlineListSelection();
	if (list) {
		return list.kind === 'supported' && list.bodyRange
			? { elementId: list.snapshot.elementId, text: list.snapshot.text, ...list.bodyRange }
			: undefined;
	}
	const surface = document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	if (!surface) {
		return undefined;
	}
	const text = readEditableText(surface);
	const range = readListActivationSelection(surface, text);
	return range && { elementId: undefined, text, start: range.start, end: range.end };
}

function letGo(): void {
	if (held) {
		held = undefined;
		document.dispatchEvent(new Event(HELD_PARAGRAPHS_EVENT));
	}
}

const isIn = (target: EventTarget | null, selector: string): boolean =>
	target instanceof Element && target.closest(selector) !== null;

function onPointerDown(event: Event): void {
	if (isIn(event.target, PANE)) {
		// The selection is still in the editor: the pointer moves the focus afterwards.
		held = readOpenEditor() ?? held;
	} else if (isIn(event.target, SLIDES)) {
		letGo();
	}
}

function onBlur(event: FocusEvent): void {
	if (isIn(event.target, INLINE_EDITOR_SELECTOR) && isIn(event.relatedTarget, PANE)) {
		held = readOpenEditor() ?? held;
	}
}

function onFocus(event: Event): void {
	if (isIn(event.target, INLINE_EDITOR_SELECTOR)) {
		letGo();
	}
}

const followed = new WeakSet<Document>();

/** Start holding paragraphs. Called by the controls that show them; more calls change nothing. */
export function followHeldParagraphs(): void {
	if (typeof document === 'undefined' || followed.has(document)) {
		return;
	}
	followed.add(document);
	// In the capture phase, before the editor's own handlers end the edit.
	document.addEventListener('pointerdown', onPointerDown, true);
	document.addEventListener('blur', onBlur, true);
	document.addEventListener('focus', onFocus, true);
}

/** The held paragraphs of `element`, as segment indexes; undefined when none of it are held. */
export function heldParagraphs(element: PptxElement): ParagraphRange | undefined {
	if (!held || !hasTextProperties(element) || !element.textSegments?.length) {
		return undefined;
	}
	if (
		(held.elementId ?? element.id) !== element.id ||
		inlineListBodyText(element.textSegments) !== held.text
	) {
		return undefined;
	}
	held.elementId = element.id;
	return paragraphsInTextRange(element.textSegments, held.start, held.end);
}
