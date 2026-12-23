import { pasteCopiedElements } from 'ooxml-ui/pptx';
import type { CompatibilityWarningToast, ElementClipboardPayload } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler } from 'pptx-viewer-core';
import { useCallback, useRef } from 'react';

/** What a paste needs to know about the clipboard and the open file. */
export interface CopiedElementsPasteInput {
	clipboardPayload: ElementClipboardPayload | null;
	setClipboardPayload?: ((payload: ElementClipboardPayload) => void) | undefined;
	/** The open file; a copy from another one is made part of it first. */
	handlerRef?: React.RefObject<PptxHandler | null> | undefined;
	/** Shows what of a copy from another file was left out. */
	onNotice?: ((toast: CompatibilityWarningToast) => void) | undefined;
}

/**
 * Paste the clipboard through the shared `pasteCopiedElements`: `insert` gets the copied element at
 * once, or, when it is from another file, after it has become part of this one.
 */
export function useCopiedElementsPaste(
	input: CopiedElementsPasteInput,
): (insert: (element: PptxElement) => void) => Promise<void> {
	const latest = useRef(input);
	latest.current = input;
	return useCallback(
		(insert) =>
			pasteCopiedElements({
				elements: () => {
					const { clipboardPayload } = latest.current;
					return clipboardPayload ? [clipboardPayload.element] : [];
				},
				deck: () => latest.current.handlerRef?.current,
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
				paste: ([element]) => {
					if (element) {
						insert(element);
					}
				},
			}),
		[],
	);
}
