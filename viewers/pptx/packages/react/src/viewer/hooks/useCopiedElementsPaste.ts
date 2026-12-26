import { pasteCopiedElements, pasteCopies, withClipboardElements } from 'ooxml-ui/pptx';
import type {
	CompatibilityWarningToast,
	ElementClipboardPayload,
	PasteSpecialFormat,
	PasteTarget,
} from 'ooxml-ui/pptx';
import type { ParsedTableStyleMap, PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { useCallback, useRef } from 'react';

/** What a paste needs to know about the clipboard and the open file. */
export interface CopiedElementsPasteInput {
	clipboardPayload: ElementClipboardPayload | null;
	setClipboardPayload?: ((payload: ElementClipboardPayload) => void) | undefined;
	/** The open file; a copy from another one is made part of it first. */
	handlerRef?: React.RefObject<PptxHandler | null> | undefined;
	/** Shows what of a copy from another file was left out, or why nothing was pasted. */
	onNotice?: ((toast: CompatibilityWarningToast) => void) | undefined;
	/** The table styles of the open file, and how to take over those that come with a table. */
	tableStyleMap?: ParsedTableStyleMap | undefined;
	setTableStyles?: ((styles: ParsedTableStyleMap) => void) | undefined;
	/** The slides of the open file. */
	slides?: readonly PptxSlide[] | undefined;
	/** What is edited now, while the file can be. */
	pasteTarget?: PasteTarget | undefined;
	/** Add elements to a slide that is not shown (any more). */
	pasteElsewhere?: ((slideId: string, elements: readonly PptxElement[]) => void) | undefined;
}

/**
 * Paste the clipboard through the shared `pasteCopiedElements`: `insert` gets the copied elements
 * at once, or, when they are from another file, after they have become part of this one. That can take a
 * while: when another slide is shown by then, the paste goes to its own slide in `format`, without
 * `insert`. `copied` replaces what is on the clipboard first.
 */
export function useCopiedElementsPaste(
	input: CopiedElementsPasteInput,
): (
	insert: (elements: readonly PptxElement[]) => void,
	format: PasteSpecialFormat,
	copied?: ElementClipboardPayload,
) => Promise<void> {
	const latest = useRef(input);
	latest.current = input;
	return useCallback((insert, format, copied) => {
		if (copied) {
			latest.current = { ...latest.current, clipboardPayload: copied };
			latest.current.setClipboardPayload?.(copied);
		}
		return pasteCopiedElements({
			elements: () => latest.current.clipboardPayload?.elements ?? [],
			deck: () => latest.current.handlerRef?.current,
			slides: () => latest.current.slides ?? [],
			target: () => latest.current.pasteTarget,
			replace: (elements) => {
				const { clipboardPayload, setClipboardPayload } = latest.current;
				if (!clipboardPayload) {
					return;
				}
				const payload = withClipboardElements(clipboardPayload, elements);
				// A paste that waits for the same elements looks before the next render.
				latest.current = { ...latest.current, clipboardPayload: payload };
				setClipboardPayload?.(payload);
			},
			notify: (toast) => latest.current.onNotice?.(toast),
			tableStyles: () => latest.current.tableStyleMap,
			setTableStyles: (styles) => {
				latest.current.setTableStyles?.(styles);
				// The next paste looks before the next render.
				latest.current = { ...latest.current, tableStyleMap: styles };
			},
			paste: (elements, elsewhere) => {
				if (elsewhere === undefined) {
					insert(elements);
				} else {
					latest.current.pasteElsewhere?.(elsewhere, pasteCopies(elements, format).inserted);
				}
			},
		});
	}, []);
}
