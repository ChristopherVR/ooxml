import type { ImagePptxElement, PptxElement, TextPptxElement } from 'ooxml-core/pptx';

import type { CanvasSize } from '../types';
import { createImageElementFromFile } from './image-file-insertion';
import { clipboardTextBox } from './canvas-text-paste';
import { imageFile } from './clipboard-image-file';
import { listenForCopiedElements, wereElementsCopied } from './element-copy-signal';
import { ELEMENT_TRANSFER_ATTRIBUTE } from './element-transfer';
import {
	CANVAS_PASTE_ROOT,
	pasteFromSystemClipboard,
	registerCanvasPaste,
	type ClipboardText,
} from './system-clipboard-paste';
import { clipboardMath } from '../../files/clipboard-math';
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
	 * Puts elements that were copied in a viewer of another window on the clipboard of this one, and
	 * pastes them. `undefined` while the host does not allow that: their text or picture is pasted.
	 */
	elementPaste?(): ((elements: readonly PptxElement[]) => void) | undefined;
}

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
		element.closest(`[${CANVAS_PASTE_ROOT}]`) === root &&
		!element.closest(TEXT_OR_DIALOG),
	);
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
	const previousRootAttribute = root.getAttribute(CANVAS_PASTE_ROOT);
	const previousTabIndex = root.getAttribute('tabindex');
	root.setAttribute(CANVAS_PASTE_ROOT, '');
	if (previousTabIndex === null) {
		root.tabIndex = 0;
	}
	const pending = new Set<AbortController>();
	let disposed = false;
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
		const { documentId, slideId } = target;
		const file = imageFile(event.clipboardData);
		if (event.clipboardData && !textOnly && options.elementPaste?.()) {
			const html = event.clipboardData.getData('text/html');
			const text = event.clipboardData.getData('text/plain');
			const pictureOnly = Boolean(file?.size && !html && !text);
			if (html.includes(ELEMENT_TRANSFER_ATTRIBUTE) || (pictureOnly && wereElementsCopied())) {
				event.preventDefault();
				const contents = { html, text, ...(file && { picture: file }) };
				void pasteFromSystemClipboard(
					root,
					() => undefined,
					async () => contents,
				);
				return;
			}
		}
		if (options.insertTextBox && event.clipboardData) {
			const html = event.clipboardData.getData('text/html');
			const plain = !file || textOnly ? event.clipboardData.getData('text/plain') : '';
			const converted: Promise<ClipboardText> | undefined =
				clipboardMath(event.clipboardData, html, plain, textOnly) ??
				(file ? undefined : clipboardRtf(event.clipboardData, html, plain, textOnly));
			if (converted) {
				event.preventDefault();
				const abort = new AbortController();
				pending.add(abort);
				void converted.then(({ html, text, math }) => {
					pending.delete(abort);
					if (disposed || abort.signal.aborted || !root.isConnected) return;
					const current = options.getTarget();
					if (current?.documentId !== documentId || current.slideId !== slideId) return;
					const box = clipboardTextBox(html, text, current.canvasSize, textOnly, math);
					if (box) options.insertTextBox?.(box);
				});
				return;
			}
			const box = clipboardTextBox(html, plain, target.canvasSize, textOnly);
			if (box) {
				event.preventDefault();
				options.insertTextBox(box);
				return;
			}
		}
		if (!file || file.size === 0) {
			return;
		}
		event.preventDefault();
		const abort = new AbortController();
		pending.add(abort);
		void createImageElementFromFile(file, target.canvasSize, abort.signal).then((element) => {
			pending.delete(abort);
			if (!element || disposed || abort.signal.aborted || !root.isConnected) {
				return;
			}
			const current = options.getTarget();
			if (current?.documentId === documentId && current.slideId === slideId) {
				options.insertElement(element);
			}
			return undefined;
		});
	};
	const unregister = registerCanvasPaste(root, options);
	const stopListening = options.elementPaste ? listenForCopiedElements() : undefined;
	root.addEventListener('keydown', onKeyDown, true);
	root.addEventListener('paste', onPaste);
	root.addEventListener('pointerdown', onPointerDown, true);
	root.addEventListener('focusin', onFocusIn);
	return () => {
		if (disposed) {
			return;
		}
		disposed = true;
		unregister();
		stopListening?.();
		root.removeEventListener('keydown', onKeyDown, true);
		root.removeEventListener('paste', onPaste);
		root.removeEventListener('pointerdown', onPointerDown, true);
		root.removeEventListener('focusin', onFocusIn);
		cancelPending();
		// The slide viewport stays a Tab stop: the slide pane owns it and outlives this
		// listener, which rebinds on every slide, so removing it would drop focus.
		if (previousTabIndex === null && !root.matches(VIEWPORT_SELECTOR)) {
			root.removeAttribute('tabindex');
		}
		if (previousRootAttribute === null) {
			root.removeAttribute(CANVAS_PASTE_ROOT);
		} else {
			root.setAttribute(CANVAS_PASTE_ROOT, previousRootAttribute);
		}
	};
}
