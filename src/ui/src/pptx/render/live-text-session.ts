/**
 * What an open plain (not list) inline editor shows, against the model it edits.
 *
 * Such an editor draws the runs itself, so nothing redraws it when the model changes under it, and
 * a format during the edit puts the typed text in the model before the edit ends. This module keeps
 * the two apart: {@link syncLiveText} shows a change somebody else made (undo, a collaborator,
 * Replace), {@link liveTextNeedsCommit} compares what is typed with the model as it is now, and
 * {@link deferWhileComposing} holds a format back until an IME has finished its characters.
 *
 * @module render/live-text-session
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { INLINE_EDITOR_SELECTOR } from './context-menu-target';
import { inlineListBodyText } from './inline-list-body';
import { readListActivationSelection } from './inline-list-activation';
import { placeCaretAtTextOffset } from './inline-caret-offset';
import { buildInlineTextCommitPatch } from './inline-text-commit';
import { readEditableText } from './inline-text-extract';
import { seedPlainInlineText } from './inline-text-seed';
import { remapTextToSegments } from './remap-text';
import { buildTextBlockStyle } from './text-block-style';

interface LiveTextSession {
	/** The text on screen when the editor opened, and the model's text then. */
	openedText: string;
	openedBody: string;
	/** The runs on screen, as the model would hold them. */
	drawn: string;
	/** The text of those runs. */
	body: string;
	/** The model seen last, while a format is drawn but not written yet; it is no change. */
	stale: string | undefined;
	seen: string;
	composing: boolean;
	afterComposition: (() => void)[];
}

const sessions = new WeakMap<HTMLElement, LiveTextSession>();

const bodyOf = (element: PptxElement): string =>
	hasTextProperties(element)
		? element.textSegments?.length
			? inlineListBodyText(element.textSegments)
			: (element.text ?? '')
		: '';

const runsKeyOf = (element: PptxElement): string =>
	hasTextProperties(element)
		? JSON.stringify([bodyOf(element), element.textSegments, element.textStyle])
		: '';

/** Start following `surface`, just seeded with the text of `element`. Once per editor. */
export function trackLiveText(surface: HTMLElement, element: PptxElement): void {
	const key = runsKeyOf(element);
	const session: LiveTextSession = {
		openedText: readEditableText(surface),
		openedBody: bodyOf(element),
		drawn: key,
		body: bodyOf(element),
		stale: undefined,
		seen: key,
		composing: false,
		afterComposition: [],
	};
	sessions.set(surface, session);
	surface.addEventListener('compositionstart', () => {
		session.composing = true;
	});
	surface.addEventListener('compositionend', () => {
		session.composing = false;
		// After the `input` event that follows, so the final characters are in the text.
		setTimeout(() => {
			for (const run of session.composing ? [] : session.afterComposition.splice(0)) {
				run();
			}
		});
	});
}

/** Record that `surface` now shows `element`, which the caller is about to write to the model. */
export function noteLiveTextDrawn(surface: HTMLElement, element: PptxElement): void {
	const session = sessions.get(surface);
	if (session) {
		session.drawn = runsKeyOf(element);
		session.body = bodyOf(element);
		session.stale = session.seen;
		// The caller writes in this same task; from then on the old model means an undo.
		queueMicrotask(() => {
			session.stale = undefined;
		});
	}
}

/**
 * Hold `run`, a format for the element `target` names, back while the open editor has an IME
 * composition: redrawing the runs under it would cut the word short. True when it was held. It runs
 * once the composition has ended, and is dropped when that editor has closed or `target` names
 * another element by then: callers read the selection again, and their patch may carry the runs of
 * the text it was made for.
 */
export function deferWhileComposing(
	target: () => string | null | undefined,
	run: () => void,
): boolean {
	const surface =
		typeof document === 'undefined'
			? null
			: document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	const session = surface ? sessions.get(surface) : undefined;
	if (!surface || !session?.composing) {
		return false;
	}
	const id = target();
	session.afterComposition.push(() => {
		if (id && surface.isConnected && target() === id) {
			run();
		}
	});
	return true;
}

/** Block-level text properties a format can change on the open editor itself. */
const SURFACE_TEXT_STYLES = [
	'color',
	'direction',
	'fontFamily',
	'fontSize',
	'fontStyle',
	'fontWeight',
	'justifyContent',
	'lineHeight',
	'textAlign',
	'textDecoration',
	'textDecorationLine',
] as const;

/** Draw the runs of `element` in `surface` again; the caller restores the selection. */
export function drawLiveText(surface: HTMLElement, element: PptxElement, text: string): void {
	if (!hasTextProperties(element)) {
		return;
	}
	const block = buildTextBlockStyle(element, { bodyLayout: true, pxLengths: true });
	for (const key of SURFACE_TEXT_STYLES) {
		// The editor's own default colour stands when the body names none.
		if (block[key] !== undefined || key !== 'color') {
			surface.style[key] = String(block[key] ?? '');
		}
	}
	surface.replaceChildren();
	seedPlainInlineText(surface, element.textSegments, text, element.textStyle);
}

/**
 * Show a model change the open editor did not make itself. New formatting goes onto the text being
 * typed; a new text (an undone edit, a replacement) replaces it, as in the list editors. Call it
 * with the current element whenever the model changes; anything the editor already shows is ignored.
 */
export function syncLiveText(surface: HTMLElement | null | undefined, element: PptxElement): void {
	const session = surface ? sessions.get(surface) : undefined;
	if (!surface || !session || !hasTextProperties(element)) {
		return;
	}
	const key = runsKeyOf(element);
	if (key === session.stale) {
		return;
	}
	session.stale = undefined;
	session.seen = key;
	if (key === session.drawn) {
		return;
	}
	if (session.composing) {
		// An editor that closed meanwhile would report this text to whoever mirrors the typing.
		session.afterComposition.push(() => {
			if (surface.isConnected) {
				syncLiveText(surface, element);
			}
		});
		return;
	}
	const replaced = bodyOf(element) !== session.body;
	session.body = bodyOf(element);
	const typed = readEditableText(surface);
	const text = replaced ? session.body : typed;
	const caret = readListActivationSelection(surface, typed)?.end;
	const textSegments =
		text === session.body
			? element.textSegments
			: remapTextToSegments(text, element.textSegments, element.textStyle);
	drawLiveText(surface, { ...element, text, textSegments } as PptxElement, text);
	session.drawn = key;
	if (caret !== undefined) {
		placeCaretAtTextOffset(surface, Math.min(caret, text.length));
	}
	if (replaced) {
		// The text changed without a keystroke; whoever mirrors the typing has to hear of it.
		surface.dispatchEvent(new InputEvent('input', { bubbles: true }));
	}
}

/**
 * Whether ending the edit with `text` has to write it: it differs from the model as it is now, which
 * may already hold text typed before a format. An untouched editor writes nothing.
 */
export function liveTextNeedsCommit(
	surface: HTMLElement | null | undefined,
	element: PptxElement,
	text: string,
): boolean {
	const session = surface ? sessions.get(surface) : undefined;
	if (session && text === session.openedText && bodyOf(element) === session.openedBody) {
		return false;
	}
	return buildInlineTextCommitPatch(element, text) !== undefined;
}
