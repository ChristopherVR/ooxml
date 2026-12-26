/**
 * Whether the system clipboard has something newer than what was copied in the viewer.
 *
 * The viewer pastes its own copy, which has all of the element, from memory. A copy made later in
 * another application has to win over it. Nothing tells a page about that, so a copy is remembered with
 * what it wrote to the system clipboard, and once the person was elsewhere or copied something else
 * here, a paste first looks whether that is still there: Ctrl+V in the browser's paste event, a
 * button by reading the clipboard, for which the browser may ask. When it cannot be known, the copy of
 * the viewer is pasted.
 *
 * @module render/newer-copy
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { readClipboardContents } from '../../files/clipboard-read';
import type { ClipboardContents } from '../../files/clipboard-read';
import type { CompatibilityWarningToast } from './compatibility-warning-toasts';
import { imageFile } from './clipboard-image-file';
import type { EditorKeyInput } from './editor-keymap';
import { isSamePicture } from './same-picture';
import { CANVAS_PASTE_ROOT, pasteFromSystemClipboard } from './system-clipboard-paste';

/** What a copy of the viewer put on the system clipboard. */
export interface OwnCopy {
	/** Names this very copy in the formatted text. */
	readonly mark: string;
	readonly text: string;
	readonly picture: Promise<Blob | null> | undefined;
	/** What of it arrived; `undefined` while it is being written, `none` when nothing did. */
	written?: 'image-and-text' | 'text' | 'none';
}

const copies = new WeakMap<PptxElement, OwnCopy>();
/** The copy that was on the clipboard when this page last knew what is there. */
let known: OwnCopy | undefined;
/** The last copy made in this page. */
let latest: OwnCopy | undefined;
let watching: AbortController | undefined;

/** From now on `copy` is on the clipboard, until the window loses the focus or the page copies. */
function setKnown(copy: OwnCopy): void {
	known = copy;
	watching?.abort();
	if (typeof window === 'undefined') return;
	const watch = (watching = new AbortController());
	const forget = (): void => {
		watch.abort();
		if (known === copy) known = undefined;
	};
	const options = { capture: true, signal: watch.signal };
	// An element of the page that loses the focus is a node; the window is not.
	const isPage = ({ target }: Event): boolean => !(target as Partial<Node> | null)?.nodeType;
	window.addEventListener('blur', (event) => isPage(event) && forget(), options);
	for (const type of ['copy', 'cut']) window.addEventListener(type, forget, options);
}

/** Remember what the copy of `elements`, the clones on the viewer's clipboard, writes. */
export function noteOwnCopy(elements: readonly PptxElement[], copy: OwnCopy): void {
	if (elements[0]) copies.set(elements[0], copy);
	latest = copy;
	setKnown(copy);
}

/** `next` are the same copy, made part of another file. */
export function continueOwnCopy(
	elements: readonly PptxElement[],
	next: readonly PptxElement[],
): void {
	const copy = elements[0] && copies.get(elements[0]);
	if (copy && next[0]) copies.set(next[0], copy);
}

/** Whether `copy` can be older than what is on the clipboard now, and can be compared with it. */
const isInDoubt = (copy: OwnCopy | undefined): copy is OwnCopy =>
	copy !== undefined && copy !== known && copy.written !== undefined && copy.written !== 'none';

const plain = (text: string | null): string => (text ?? '').replace(/\r\n?/gu, '\n').trim();

/** Whether the clipboard still has `copy`; `undefined` when only the pictures can tell. */
function isStillThere(copy: OwnCopy, now: ClipboardContents): boolean | undefined {
	const html = now.html ?? '';
	const text = plain(now.text);
	if (html.includes(copy.mark)) return true;
	// Emptied, or with something that cannot be pasted here.
	if (!html && !text && !now.picture) return true;
	if (text !== plain(copy.text)) return false;
	if (now.picture) return copy.written === 'text' ? false : undefined;
	return !html;
}

async function hasNewer(copy: OwnCopy, now: ClipboardContents): Promise<boolean> {
	const same =
		isStillThere(copy, now) ?? (await isSamePicture((await copy.picture) ?? null, now.picture!));
	if (same) setKnown(copy);
	return !same;
}

/**
 * The Paste button or menu command while the viewer's clipboard holds `copied`. Returns `false` when
 * that is to be pasted now. Otherwise this pastes what is newer, or calls `pasteOwn` when it turns
 * out that nothing is.
 */
export function pasteNewerCopy(
	root: HTMLElement | null | undefined,
	copied: readonly PptxElement[] | null | undefined,
	pasteOwn: () => void,
	notify: (toast: CompatibilityWarningToast) => void,
): boolean {
	if (!copied?.length) {
		void pasteFromSystemClipboard(root, notify);
		return true;
	}
	const copy = copies.get(copied[0]!);
	if (!isInDoubt(copy) || !root) return false;
	void (async () => {
		const now = await readClipboardContents(true).catch(() => null);
		if (now && (await hasNewer(copy, now)))
			await pasteFromSystemClipboard(root, notify, async () => now);
		else pasteOwn();
	})();
	return true;
}

interface WaitingPaste {
	readonly copy: OwnCopy;
	readonly pasteOwn: () => void;
	readonly timer: ReturnType<typeof setTimeout>;
}

/** Key presses whose paste event is still to come, in their order. */
const waiting: WaitingPaste[] = [];
/** A browser that sends no paste event (Ctrl+V on a Mac) gets the viewer's own copy after this. */
const PASTE_EVENT_TIMEOUT = 1000;

/** What a paste event brings; only readable while it is handled. */
function contentsOf(data: DataTransfer): ClipboardContents {
	const picture = imageFile(data);
	return {
		html: data.getData('text/html'),
		text: data.getData('text/plain'),
		...(picture && { picture }),
	};
}

function onPaste(event: ClipboardEvent): void {
	const next = waiting.shift();
	if (waiting.length === 0) removePasteListener();
	if (!next) return;
	clearTimeout(next.timer);
	const take = (): void => {
		event.preventDefault();
		event.stopImmediatePropagation();
	};
	const { clipboardData: data } = event;
	if (!data) {
		take();
		next.pasteOwn();
		return;
	}
	const target = (event.target as Element | null)?.closest?.(`[${CANVAS_PASTE_ROOT}]`);
	const now = contentsOf(data);
	// The listeners of the slide take what is newer from here.
	if (target && isStillThere(next.copy, now) === false) return;
	take();
	const root = target ?? document.querySelector(`[${CANVAS_PASTE_ROOT}]`);
	void (async () => {
		if (root && (await hasNewer(next.copy, now)))
			await pasteFromSystemClipboard(
				root as HTMLElement,
				() => undefined,
				async () => now,
			);
		else next.pasteOwn();
	})();
}

const removePasteListener = (): void => window.removeEventListener('paste', onPaste, true);

/** The keys for which a browser sends a paste event. */
const isPasteChord = (event: EditorKeyInput): boolean =>
	Boolean(event.ctrlKey || event.metaKey) &&
	!event.altKey &&
	!event.shiftKey &&
	event.key.toLowerCase() === 'v';

/**
 * A press of Ctrl+V while something was copied in the viewer. Returns `true` when the browser has to
 * send its paste event before it is known what is newer: leave the press to it then. What is pasted in
 * the end is what is newer, or `pasteOwn` is called.
 */
export function awaitPasteEvent(event: EditorKeyInput, pasteOwn: () => void): boolean {
	const copy = latest;
	if (!isInDoubt(copy) || !isPasteChord(event)) return false;
	if (waiting.length === 0) window.addEventListener('paste', onPaste, true);
	const entry: WaitingPaste = {
		copy,
		pasteOwn,
		timer: setTimeout(() => {
			waiting.splice(waiting.indexOf(entry), 1);
			if (waiting.length === 0) removePasteListener();
			pasteOwn();
		}, PASTE_EVENT_TIMEOUT),
	};
	waiting.push(entry);
	return true;
}
