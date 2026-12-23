import { pendingSlidesIntact } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import type { Ref } from 'vue';

/**
 * Write a slide edit as one undo step; answers whether it landed. While a deck still parses an edit
 * of a slide that is not there yet is refused by `slides` itself, which says so on screen. Such an
 * edit is no step, so Undo has nothing empty to take back and Redo stays.
 */
export function commitSlides(
	slides: Ref<PptxSlide[]>,
	next: PptxSlide[],
	pushHistory: () => void,
): boolean {
	const lands = pendingSlidesIntact(next);
	if (lands) {
		pushHistory();
	}
	slides.value = next;
	return lands;
}
