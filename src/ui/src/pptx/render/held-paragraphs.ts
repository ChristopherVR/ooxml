/**
 * The paragraphs that were being edited when the user went to the Format pane.
 *
 * A click into the pane ends the text edit, and with it the selection. The paragraphs it stood in
 * are held until the user goes back to the slide or to the text, so the paragraph fields of the
 * pane go on showing and changing those. They are held as a range of the text, which follows a
 * change of that text by a co-author or an undo. Where they cannot be found again they are lost: a
 * value typed for them is dropped, never given to the whole box, and the next field one goes to is
 * about the whole box again.
 *
 * Characters that were selected in them are held as well, for the character fields. Those are lost
 * as soon as anything in them changes, and then the character fields alone go back to the box.
 *
 * @module render/held-paragraphs
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import { followCharacters, followTextRange } from 'ooxml-core/pptx/editor/render/held-text-range';
import type { TextRange } from 'ooxml-core/pptx/editor/render/held-text-range';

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
	/** The key or press by which the text was left. */
	gesture: number;
	/** Whether the text last read does not have them any more. */
	isLost?: boolean;
	/** The characters that were selected, with the text they were last found in; none for a caret. */
	characters?: HeldCharacters;
}

interface HeldCharacters extends TextRange {
	text: string;
	isLost?: boolean;
}

/** The text left as `text` with `range` selected in it, or the caret there. */
const heldText = (elementId: string | undefined, text: string, range: TextRange): HeldText => ({
	elementId,
	text,
	start: range.start,
	end: range.end,
	gesture,
	...(range.end > range.start ? { characters: { text, start: range.start, end: range.end } } : {}),
});

/** Counts the keys and presses. */
let gesture = 0;
let held: HeldText | undefined;
/** Whether the user moved last with a key, as opposed to the pointer. */
let byKeyboard = false;

/** What the open editor has selected; undefined with none open, or no caret in it. */
function readOpenEditor(): HeldText | undefined {
	const list = getActiveInlineListSelection();
	if (list) {
		return list.kind === 'supported' && list.bodyRange
			? heldText(list.snapshot.elementId, list.snapshot.text, list.bodyRange)
			: undefined;
	}
	const surface = document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	if (!surface) {
		return undefined;
	}
	const text = readEditableText(surface);
	const range = readListActivationSelection(surface, text);
	return range && heldText(undefined, text, range);
}

function hold(next: HeldText | undefined): void {
	held = next;
	document.dispatchEvent(new Event(HELD_PARAGRAPHS_EVENT));
}

function letGo(): void {
	if (held) {
		hold(undefined);
	}
}

/** Let go of what is lost: the characters alone, or the paragraphs with them. */
function letGoLost(): void {
	if (held?.isLost) {
		letGo();
	} else if (held) {
		const { characters: _lost, ...paragraphs } = held;
		hold(paragraphs);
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

/** Lost text is let go by the next thing the user turns to, not while the text closes. */
const isLostBefore = (): boolean =>
	(held?.isLost === true || held?.characters?.isLost === true) && held.gesture !== gesture;

/** A button can act without taking the focus from a field, whose value is still for the lost ones. */
function onClick(event: Event): void {
	// The field with all its parts, such as the step buttons of a number box.
	const field = isIn(document.activeElement, PANE) ? document.activeElement : null;
	if (!isLostBefore() || (field && event.composedPath().includes(field))) {
		return;
	}
	const focused = field && deepActiveElement(document);
	if (focused instanceof HTMLElement) {
		focused.blur();
	}
	letGoLost();
}

function onPointerDown(event: Event): void {
	gesture++;
	byKeyboard = false;
	if (isIn(event.target, PANE)) {
		// The selection is still in the editor: the pointer moves the focus afterwards.
		held = readOpenEditor() ?? held;
	} else if (isIn(event.target, SLIDES)) {
		returnToSlides(event.target as Element);
	}
}

function onKeyDown(event: Event): void {
	gesture++;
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

let lastFocus: WeakRef<Element> | undefined;

function onFocus(event: Event): void {
	const isOther = event.target !== lastFocus?.deref();
	lastFocus = event.target instanceof Element ? new WeakRef(event.target) : undefined;
	if (isOther && isLostBefore()) {
		// The field left before this one has written its value. The window can also come back to it.
		letGoLost();
	}
	if (
		isIn(event.target, INLINE_EDITOR_SELECTOR) ||
		(byKeyboard && isIn(event.target, SLIDES) && !isIn(event.target, PANE))
	) {
		letGo();
	}
}

/**
 * Start holding paragraphs. Called by the controls that show them. A page keeps the same listener
 * once, so more calls change nothing.
 */
export function followHeldParagraphs(): void {
	if (typeof document === 'undefined') {
		return;
	}
	// In the capture phase, before the editor's own handlers end the edit.
	document.addEventListener('pointerdown', onPointerDown, true);
	document.addEventListener('keydown', onKeyDown, true);
	document.addEventListener('blur', onBlur, true);
	document.addEventListener('focus', onFocus, true);
	document.addEventListener('click', onClick, true);
}

/** The held paragraphs of `element`, as segment indexes; undefined when none of it are held. */
export function heldParagraphs(element: PptxElement): ParagraphRange | undefined {
	if (!held || !hasTextProperties(element)) {
		return undefined;
	}
	const { textSegments = [] } = element;
	const text = textSegments.length ? inlineListBodyText(textSegments) : (element.text ?? '');
	if (held.elementId === undefined && text === held.text) {
		held.elementId = element.id;
	}
	if (held.elementId !== element.id) {
		return undefined;
	}
	const range = followTextRange(held.text, text, held);
	// The place that was certain last is kept: the text it was in can come back.
	held = range ? { ...held, ...range, text, isLost: false } : { ...held, isLost: true };
	const { characters } = held;
	if (characters) {
		const now = followCharacters(characters.text, text, characters);
		held.characters = now ? { ...now, text } : { ...characters, isLost: true };
	}
	return range && paragraphsInTextRange(textSegments, range.start, range.end);
}

/** Whether paragraphs of `element` are held that its text does not have any more. */
export function areHeldParagraphsLost(element: PptxElement): boolean {
	return !heldParagraphs(element) && held?.elementId === element.id && held.isLost === true;
}

/** The characters of `element` that were selected, as a range of its text; undefined for none. */
export function heldCharacters(element: PptxElement): TextRange | undefined {
	const { characters } = (heldParagraphs(element) && held) || {};
	return characters && !characters.isLost
		? { start: characters.start, end: characters.end }
		: undefined;
}

/** Whether characters of `element` are held that its text does not have any more. */
export function areHeldCharactersLost(element: PptxElement): boolean {
	heldParagraphs(element);
	return held?.elementId === element.id && held.characters?.isLost === true;
}

/** Whether a character field is about selected characters of the element, found again or not. */
export const hasHeldCharacters = (elementId: string): boolean =>
	held?.elementId === elementId && held.characters !== undefined;
