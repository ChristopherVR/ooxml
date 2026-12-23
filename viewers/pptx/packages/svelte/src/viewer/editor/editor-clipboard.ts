import type { ElementClipboardPayload, PastedElement, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	buildElementClipboardPayload,
	findSlideElement,
	mapSlideElements,
	pasteCopies,
	replaceElementsById,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';

/**
 * Pure clipboard mutations for the Svelte editor's Ctrl+C/X/V and Home tab
 * Clipboard group. The reusable, framework-agnostic payload shape and clone
 * logic (fresh id, small paste offset) live in the shared
 * `render/element-clipboard` module; this file only lifts them to the
 * slide-array shape `EditorState` stores, mirroring `editor-mutations.ts`.
 */

/** Build a clipboard payload from the element with `elementId`, or `null`. */
export function copyElementToClipboard(
	slides: readonly PptxSlide[],
	slideIndex: number,
	elementId: string,
): ElementClipboardPayload | null {
	const source = findSlideElement(slides, slideIndex, elementId);
	return source ? buildElementClipboardPayload(source, false) : null;
}

/**
 * Clone the clipboard payload's elements (fresh ids, offset) and append them to
 * the given slide. Returns the new slide array plus the id of the first copy.
 */
export function pasteClipboardElement(
	slides: readonly PptxSlide[],
	slideIndex: number,
	payload: ElementClipboardPayload,
	intoTemplate = false,
): { slides: PptxSlide[]; newId: string } | null {
	const result = pasteClipboardElementsWithFormat(
		slides,
		slideIndex,
		payload,
		'keep-source-formatting',
		intoTemplate,
	);
	const first = result?.pasted[0];
	return result && first ? { slides: result.slides, newId: first.id } : null;
}

/**
 * Paste Special (Ctrl+Alt+V) / the dialog's OK: clone the clipboard payload
 * and insert it with `format` already applied. Returns the ids of the inserted
 * elements with their own pristine "Keep Source Formatting" clones, so the Paste
 * Options toolbar can re-derive from them non-cumulatively later.
 */
export function pasteClipboardElementsWithFormat(
	slides: readonly PptxSlide[],
	slideIndex: number,
	payload: ElementClipboardPayload,
	format: PasteSpecialFormat,
	intoTemplate = false,
): { slides: PptxSlide[]; pasted: PastedElement[] } | null {
	if (!slides[slideIndex]) {
		return null;
	}
	const { inserted, pasted } = pasteCopies(payload.elements, format, { intoTemplate });
	return {
		slides: mapSlideElements(slides, slideIndex, (elements) => [...elements, ...inserted]),
		pasted,
	};
}

/** Replace elements by id on `slideIndex` (Paste Options toolbar / picture rasterize). */
export function replaceSlideElements(
	slides: readonly PptxSlide[],
	slideIndex: number,
	next: readonly PptxElement[],
): PptxSlide[] {
	return mapSlideElements(slides, slideIndex, (elements) => replaceElementsById(elements, next));
}
