import { computeColorFilter } from '../export/print-document';
import type { PrintColorMode } from '../export/print-document';

/**
 * View > Color/Grayscale: how the editing canvas (and the thumbnails) are shown. A viewer
 * preference on the viewer root, like View Gridlines: never written to the deck, no undo step, and
 * the filter is the same one the print dialog applies ({@link computeColorFilter}). Exports and the
 * slide show render their own tree, or are excluded by `data-pptx-presenting`.
 *
 * @module render/view-color-mode
 */

/** Root attribute the editor stylesheet reads; absent while the view is in colour. */
export const VIEW_COLOR_MODE_ATTRIBUTE = 'data-pptx-color-view';

/**
 * On the element around the slide of the editing canvas, in every binding; never while that stage
 * runs the slide show. The filter sits here, not on the slide: some viewers export the live slide,
 * and its own filter would colour the picture (and turn a PDF page into one).
 */
export const SLIDE_FRAME_ATTRIBUTE = 'data-pptx-slide-frame';

export type ViewColorMode = PrintColorMode;
export const VIEW_COLOR_MODES: readonly ViewColorMode[] = ['color', 'grayscale', 'blackAndWhite'];

/** The `filter:` declaration for a view mode (the print filter; empty for colour). */
export const viewColorFilter = computeColorFilter;

/** The element of a viewer that holds the preference: the nearest ancestor of `from` with a canvas. */
export function findViewColorRoot(from: Element): Element | null {
	let node: Element | null = from;
	while (node) {
		if (node.querySelector('[data-pptx-viewport]')) return node;
		const parent: Element | null = node.parentElement;
		node = parent ?? (node.getRootNode() as ShadowRoot).host ?? null;
	}
	return null;
}

export function getViewColorMode(root: Element | null): ViewColorMode {
	const value = root?.getAttribute(VIEW_COLOR_MODE_ATTRIBUTE);
	return value === 'grayscale' || value === 'blackAndWhite' ? value : 'color';
}

export function setViewColorMode(root: Element, mode: ViewColorMode): void {
	if (mode === 'color') root.removeAttribute(VIEW_COLOR_MODE_ATTRIBUTE);
	else root.setAttribute(VIEW_COLOR_MODE_ATTRIBUTE, mode);
}
