/**
 * The paragraphs that were being edited when the user went to the Format pane.
 *
 * A click into the pane ends the text edit, and with it the selection. The paragraphs it stood in
 * are held until the user goes back to the slide or to the text, so the paragraph fields of the
 * pane go on showing and changing those. They are held as a range of the text: a change of that
 * text, by a co-author or an undo, lets them go.
 *
 * @module render/held-paragraphs
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { deepActiveElement } from '../../composed';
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
/** Whether the user moved last with a key, as opposed to the pointer. */
let byKeyboard = false;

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

/**
 * Go back to the slide with a press on `target`. A pane field that writes its value on `change`
 * would do so when the focus moves: after the press, with the paragraphs let go and the element
 * perhaps deselected. It is left here first, on the way down to the slides, where the viewer has
 * noted what was pressed (writing a value can draw the slide again) and has not acted on it yet.
 */
function returnToSlides(target: Element): void {
	const focused = isIn(document.activeElement, PANE) ? deepActiveElement(document) : null;
	if (!(focused instanceof HTMLElement)) {
		letGo();
		return;
	}
	target.closest(SLIDES)?.addEventListener(
		'pointerdown',
		() => {
			focused.blur();
			letGo();
		},
		{ capture: true, once: true },
	);
}

function onPointerDown(event: Event): void {
	byKeyboard = false;
	if (isIn(event.target, PANE)) {
		// The selection is still in the editor: the pointer moves the focus afterwards.
		held = readOpenEditor() ?? held;
	} else if (isIn(event.target, SLIDES)) {
		returnToSlides(event.target as Element);
	}
}

function onKeyDown(event: Event): void {
	byKeyboard = true;
	// The text still had the focus, after a press on the pane that did not take it: what the keys
	// do there (Escape above all) decides again what is selected.
	if (isIn(event.target, INLINE_EDITOR_SELECTOR)) {
		letGo();
	}
}

function onBlur(event: FocusEvent): void {
	if (isIn(event.target, INLINE_EDITOR_SELECTOR) && isIn(event.relatedTarget, PANE)) {
		held = readOpenEditor() ?? held;
	}
}

function onFocus(event: Event): void {
	if (
		isIn(event.target, INLINE_EDITOR_SELECTOR) ||
		(byKeyboard && isIn(event.target, SLIDES) && !isIn(event.target, PANE))
	) {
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
	document.addEventListener('keydown', onKeyDown, true);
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
