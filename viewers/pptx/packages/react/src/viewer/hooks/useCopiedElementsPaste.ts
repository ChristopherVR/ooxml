import { applyPasteSpecialFormat, cloneElementForPaste, pasteCopiedElements } from 'ooxml-ui/pptx';
import type {
	CompatibilityWarningToast,
	ElementClipboardPayload,
	PasteSpecialFormat,
	PasteTarget,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { useCallback, useRef } from 'react';

/** What a paste needs to know about the clipboard and the open file. */
export interface CopiedElementsPasteInput {
	clipboardPayload: ElementClipboardPayload | null;
	setClipboardPayload?: ((payload: ElementClipboardPayload) => void) | undefined;
	/** The open file; a copy from another one is made part of it first. */
	handlerRef?: React.RefObject<PptxHandler | null> | undefined;
	/** Shows what of a copy from another file was left out, or why nothing was pasted. */
	onNotice?: ((toast: CompatibilityWarningToast) => void) | undefined;
	/** The slides of the open file. */
	slides?: readonly PptxSlide[] | undefined;
	/** What is edited now, while the file can be. */
	pasteTarget?: PasteTarget | undefined;
	/** Add an element to a slide that is not shown (any more). */
	pasteElsewhere?: ((slideId: string, element: PptxElement) => void) | undefined;
}

/**
 * Paste the clipboard through the shared `pasteCopiedElements`: `insert` gets the copied element at
 * once, or, when it is from another file, after it has become part of this one. That can take a
 * while: when another slide is shown by then, the paste goes to its own slide in `format`, without
 * `insert`.
 */
export function useCopiedElementsPaste(
	input: CopiedElementsPasteInput,
): (insert: (element: PptxElement) => void, format: PasteSpecialFormat) => Promise<void> {
	const latest = useRef(input);
	latest.current = input;
	return useCallback(
		(insert, format) =>
			pasteCopiedElements({
				elements: () => {
					const { clipboardPayload } = latest.current;
					return clipboardPayload ? [clipboardPayload.element] : [];
				},
				deck: () => latest.current.handlerRef?.current,
				slides: () => latest.current.slides ?? [],
				target: () => latest.current.pasteTarget,
				replace: ([element]) => {
					const { clipboardPayload, setClipboardPayload } = latest.current;
					if (!element || !clipboardPayload) {
						return;
					}
					const payload = { ...clipboardPayload, element };
					// A paste that waits for the same element looks before the next render.
					latest.current = { ...latest.current, clipboardPayload: payload };
					setClipboardPayload?.(payload);
				},
				notify: (toast) => latest.current.onNotice?.(toast),
				paste: ([element], elsewhere) => {
					if (element && elsewhere === undefined) {
						insert(element);
					} else if (element && elsewhere !== undefined) {
						const pasted = applyPasteSpecialFormat(cloneElementForPaste(element), format);
						latest.current.pasteElsewhere?.(elsewhere, pasted);
					}
				},
			}),
		[],
	);
}
