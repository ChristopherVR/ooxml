/**
 * The Paste command of the ribbon and the right-click menus for what was copied in another
 * application. Ctrl+V gets that from the browser's paste event; a button has to ask for it, and the
 * browser may ask the person first. The bindings come here through `pasteNewerCopy`: when the
 * viewer's own clipboard is empty, or has something older. What arrives goes the way of a paste event:
 * the listeners of `attachEditorImagePaste` and `attachInlineRichPaste` on the same root say where.
 *
 * @module render/system-clipboard-paste
 */
import type { MathmlReader } from 'ooxml-core/math';
import { readClipboardMath } from '../../files/clipboard-math';
import { readClipboardContents, type ClipboardContents } from '../../files/clipboard-read';
import { clipboardTextBox } from './canvas-text-paste';
import type { CompatibilityWarningToast } from './compatibility-warning-toasts';
import type { EditorImagePasteOptions } from './editor-image-paste';
import { notPasted } from './element-copy-source';
import { takeTransferredElements } from './element-transfer';
import { createImageElementFromFile } from './image-file-insertion';

export interface ClipboardText {
	html: string;
	text: string;
	/** What makes equations of the formulas in `html`, when it has any. */
	math?: MathmlReader;
}

/**
 * Paste into the inline text editor that has the focus, at its selection of now; `undefined` when
 * none is open. The promise tells whether the editor was still the same when the content arrived.
 */
export type InlineSystemPaste = (
	content: Promise<ClipboardText | undefined>,
) => Promise<boolean> | undefined;

/** Marks the element that the paste listeners of a slide are attached to. */
export const CANVAS_PASTE_ROOT = 'data-pptx-image-paste-root';

const canvases = new WeakMap<HTMLElement, EditorImagePasteOptions>();
const inlineEditors = new WeakMap<HTMLElement, InlineSystemPaste>();

function register<T>(surfaces: WeakMap<HTMLElement, T>, root: HTMLElement, surface: T): () => void {
	surfaces.set(root, surface);
	return () => {
		if (surfaces.get(root) === surface) surfaces.delete(root);
	};
}

/** The slide of the viewer `root` as the place of a paste; returns the end of that. */
export const registerCanvasPaste = (
	root: HTMLElement,
	options: EditorImagePasteOptions,
): (() => void) => register(canvases, root, options);

/** The inline text editors of the viewer `root` as the place of a paste; returns the end of that. */
export const registerInlinePaste = (root: HTMLElement, paste: InlineSystemPaste): (() => void) =>
	register(inlineEditors, root, paste);

/**
 * Read the clipboard of the system and paste it into the viewer `root` (the element that its paste
 * listeners are attached to): into the inline text editor that is open, or else onto the slide.
 * Call it from the click itself, since the browser only answers a person. A paste that comes to
 * nothing says why through `notify`. Never rejects. `read` gives what was read already.
 */
export async function pasteFromSystemClipboard(
	root: HTMLElement | null | undefined,
	notify: (toast: CompatibilityWarningToast) => void,
	read: () => Promise<ClipboardContents | null> = () => readClipboardContents(true),
): Promise<void> {
	if (!root) {
		notify(notPasted('clipboardNotHere'));
		return;
	}
	let refused = false;
	const reading = read().catch(() => {
		refused = true;
		return null;
	});
	const text = reading.then((contents): ClipboardText | Promise<ClipboardText> | undefined => {
		if (!contents) return undefined;
		const html = contents.html || contents.rtf?.html || '';
		const plain = contents.text ?? '';
		return readClipboardMath(html, plain) ?? { html, text: plain };
	});
	const inline = inlineEditors.get(root)?.(text);
	if (inline) {
		const landed = await inline;
		const content = await text;
		if (refused) notify(notPasted('clipboardDenied'));
		else if (!content?.html && !content?.text) notify(notPasted('clipboardEmpty'));
		else if (!landed) notify(notPasted('textClosed'));
		return;
	}
	// The menu that the command came from closes first: nothing can be pasted while it is open.
	await new Promise((resolve) => setTimeout(resolve, 0));
	const target = canvases.get(root)?.getTarget();
	if (!target) {
		notify(notPasted('clipboardNotHere'));
		return;
	}
	const contents = await reading;
	if (refused || !contents) {
		// The keyboard, which the notice names, pastes where the focus is.
		root.focus({ preventScroll: true });
		notify(notPasted('clipboardDenied'));
		return;
	}
	/** The slide it was meant for, while that is still shown and can be edited. */
	const destination = (): EditorImagePasteOptions | undefined => {
		const options = canvases.get(root);
		const now = options?.getTarget();
		return now?.documentId === target.documentId && now.slideId === target.slideId
			? options
			: undefined;
	};
	const elements = destination()?.elementPaste?.() && (await takeTransferredElements(contents));
	if (elements) {
		const paste = destination()?.elementPaste?.();
		if (paste) paste(elements);
		else notify(notPasted('slideGone'));
		return;
	}
	const { picture } = contents;
	const { html, text: plain, math } = (await text)!;
	// A picture that comes with its address as text is a picture.
	const box = clipboardTextBox(html, picture ? '' : plain, target.canvasSize, false, math);
	const element =
		box ?? (picture ? await createImageElementFromFile(picture, target.canvasSize) : undefined);
	const place = destination();
	if (!element) notify(notPasted(picture || plain.trim() ? 'failed' : 'clipboardEmpty'));
	else if (!place) notify(notPasted('slideGone'));
	else if (element.type === 'text') place.insertTextBox?.(element);
	else place.insertElement(element);
}
