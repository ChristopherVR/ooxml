import type { ImagePptxElement, TextPptxElement } from 'ooxml-core/pptx';

import type { CanvasSize } from '../types';
import { createImageElementFromFile } from './image-file-insertion';
import { clipboardTextBox } from './canvas-text-paste';
import { listenForCopiedElements } from './element-copy-signal';
import {
	ELEMENT_TRANSFER_ATTRIBUTE,
	mayHoldElements,
	readTransferredElements,
	type TransferredElements,
} from './element-transfer';
import { clipboardRtf } from '../../files/clipboard-rtf';

/** A currently editable slide. Return null while loading or outside canvas editing. */
export interface EditorImagePasteTarget {
	documentId: object;
	slideId: string;
	canvasSize: CanvasSize;
}

export interface EditorImagePasteOptions {
	getCanvas(): HTMLElement | null;
	getTarget(): EditorImagePasteTarget | null;
	/** Use the normal editor command so selection, dirty state and Undo stay consistent. */
	insertElement(element: ImagePptxElement): void;
	/** A native HTML or text paste outside an inline editor creates a text box. */
	insertTextBox?(element: TextPptxElement): void;
	/**
	 * Elements copied in a viewer of another window: add all of them in one step, select them and
	 * show the notice. Without it such a paste gives their text or picture.
	 */
	insertElements?(pasted: TransferredElements): void;
}

const ROOT_ATTRIBUTE = 'data-pptx-image-paste-root';
const VIEWPORT_SELECTOR = '[data-pptx-viewport]';
const TEXT_OR_DIALOG =
	'input, textarea, select, [contenteditable]:not([contenteditable="false"]), ' +
	'[role="textbox"], [role="menu"], [role="menuitem"], [role="dialog"], dialog';

function isCanvasTarget(root: HTMLElement, canvas: HTMLElement, node: EventTarget | null): boolean {
	const element = node as Element | null;
	return Boolean(
		element?.nodeType === 1 &&
		// The root, the canvas, or anything between them (the focusable slide viewport).
		(element.contains(canvas) || canvas.contains(element)) &&
		element.closest(`[${ROOT_ATTRIBUTE}]`) === root &&
		!element.closest(TEXT_OR_DIALOG),
	);
}

function imageFile(clipboard: DataTransfer | null): File | null {
	if (!clipboard) {
		return null;
	}
	const file = Array.from(clipboard.files).find((entry) => entry.type.startsWith('image/'));
	if (file) {
		return file;
	}
	for (const item of Array.from(clipboard.items)) {
		if (item.kind === 'file' && item.type.startsWith('image/')) {
			const image = item.getAsFile();
			if (image) {
				return image;
			}
		}
	}
	return null;
}

/**
 * Handle native image paste for one focused canvas, without changing the
 * editor's internal element-clipboard keyboard priority. Bind once per viewer.
 * Dispose on document/load/slide transitions as well as unmount, including an
 * away-and-back navigation or a reload that reuses the same handler object.
 */
export function attachEditorImagePaste(
	root: HTMLElement,
	options: EditorImagePasteOptions,
): () => void {
	const previousRootAttribute = root.getAttribute(ROOT_ATTRIBUTE);
	const previousTabIndex = root.getAttribute('tabindex');
	root.setAttribute(ROOT_ATTRIBUTE, '');
	if (previousTabIndex === null) {
		root.tabIndex = 0;
	}
	const pending = new Set<AbortController>();
	let disposed = false;
	const stopListening = options.insertElements ? listenForCopiedElements() : undefined;
	const cancelPending = (): void => {
		for (const abort of pending) {
			abort.abort();
		}
		pending.clear();
	};
	const onFocusIn = (event: FocusEvent): void => {
		const canvas = options.getCanvas();
		if (!canvas || !isCanvasTarget(root, canvas, event.target)) {
			cancelPending();
		}
	};
	const onPointerDown = (event: PointerEvent): void => {
		const canvas = options.getCanvas();
		if (
			event.button === 0 &&
			canvas &&
			root.isConnected &&
			root.contains(canvas) &&
			canvas.contains(event.target as Node) &&
			isCanvasTarget(root, canvas, event.target)
		) {
			// Keep native paste routed here after a prevented canvas gesture, even
			// when focus previously belonged to a ribbon button or inline editor.
			root.focus({ preventScroll: true, focusVisible: false });
		}
	};

	/** A paste that ends after its event: `target` is the slide it began on, while that is shown. */
	const begin = ({ documentId, slideId }: EditorImagePasteTarget) => {
		const abort = new AbortController();
		pending.add(abort);
		return {
			signal: abort.signal,
			end: () => pending.delete(abort),
			target: (): EditorImagePasteTarget | undefined => {
				if (disposed || abort.signal.aborted || !root.isConnected) return undefined;
				const current = options.getTarget();
				return current?.documentId === documentId && current.slideId === slideId
					? current
					: undefined;
			},
		};
	};
	const insertText = (
		html: string,
		plain: string,
		size: CanvasSize,
		textOnly: boolean,
	): boolean => {
		const box = options.insertTextBox && clipboardTextBox(html, plain, size, textOnly);
		if (!box) return false;
		options.insertTextBox?.(box);
		return true;
	};
	const insertPicture = (file: File, target: EditorImagePasteTarget): void => {
		const paste = begin(target);
		void createImageElementFromFile(file, target.canvasSize, paste.signal).then((element) => {
			paste.end();
			if (element && paste.target()) options.insertElement(element);
			return undefined;
		});
	};
	/** The elements of a copy in another window; its text or picture when they cannot be read. */
	const insertCopiedElements = async (
		target: EditorImagePasteTarget,
		copy: { html: string; plain: string; file: File | null; pictureOnly: boolean },
	): Promise<void> => {
		const paste = begin(target);
		const mayRead = await mayHoldElements(copy.html, copy.pictureOnly);
		const found = mayRead ? await readTransferredElements() : undefined;
		paste.end();
		const current = paste.target();
		if (!current) return;
		if (found) options.insertElements?.(found);
		else if (!insertText(copy.html, copy.file ? '' : copy.plain, current.canvasSize, false))
			if (copy.file?.size) insertPicture(copy.file, current);
	};

	let plainNext = false;
	const onKeyDown = (event: KeyboardEvent): void => {
		plainNext =
			(event.ctrlKey || event.metaKey) && event.shiftKey && event.key.toLowerCase() === 'v';
	};
	const onPaste = (event: ClipboardEvent): void => {
		const textOnly = plainNext;
		plainNext = false;
		const canvas = options.getCanvas();
		if (
			disposed ||
			event.defaultPrevented ||
			!canvas ||
			!root.isConnected ||
			!root.contains(canvas) ||
			!isCanvasTarget(root, canvas, event.target) ||
			!isCanvasTarget(root, canvas, root.ownerDocument.activeElement)
		) {
			return;
		}
		const target = options.getTarget();
		if (
			!target ||
			!Number.isFinite(target.canvasSize.width) ||
			target.canvasSize.width <= 0 ||
			!Number.isFinite(target.canvasSize.height) ||
			target.canvasSize.height <= 0
		) {
			return;
		}
		const file = imageFile(event.clipboardData);
		if (options.insertElements && event.clipboardData && !textOnly) {
			const html = event.clipboardData.getData('text/html');
			const plain = event.clipboardData.getData('text/plain');
			const pictureOnly = Boolean(file?.size && !html && !plain);
			if (pictureOnly || html.includes(ELEMENT_TRANSFER_ATTRIBUTE)) {
				event.preventDefault();
				void insertCopiedElements(target, { html, plain, file, pictureOnly });
				return;
			}
		}
		if (options.insertTextBox && event.clipboardData) {
			const html = event.clipboardData.getData('text/html');
			const plain = !file || textOnly ? event.clipboardData.getData('text/plain') : '';
			const rtf = !file && clipboardRtf(event.clipboardData, html, plain, textOnly);
			if (rtf) {
				event.preventDefault();
				const paste = begin(target);
				void rtf.then((content) => {
					paste.end();
					const current = paste.target();
					if (current) insertText(content.html, content.text, current.canvasSize, textOnly);
				});
				return;
			}
			if (insertText(html, plain, target.canvasSize, textOnly)) {
				event.preventDefault();
				return;
			}
		}
		if (!file || file.size === 0) {
			return;
		}
		event.preventDefault();
		insertPicture(file, target);
	};
	root.addEventListener('keydown', onKeyDown, true);
	root.addEventListener('paste', onPaste);
	root.addEventListener('pointerdown', onPointerDown, true);
	root.addEventListener('focusin', onFocusIn);
	return () => {
		if (disposed) {
			return;
		}
		disposed = true;
		root.removeEventListener('keydown', onKeyDown, true);
		root.removeEventListener('paste', onPaste);
		root.removeEventListener('pointerdown', onPointerDown, true);
		root.removeEventListener('focusin', onFocusIn);
		stopListening?.();
		cancelPending();
		// The slide viewport stays a Tab stop: the slide pane owns it and outlives this
		// listener, which rebinds on every slide, so removing it would drop focus.
		if (previousTabIndex === null && !root.matches(VIEWPORT_SELECTOR)) {
			root.removeAttribute('tabindex');
		}
		if (previousRootAttribute === null) {
			root.removeAttribute(ROOT_ATTRIBUTE);
		} else {
			root.setAttribute(ROOT_ATTRIBUTE, previousRootAttribute);
		}
	};
}
