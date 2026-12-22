import { createLiveParagraphs } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { computed, onBeforeUnmount, onMounted, shallowRef } from 'vue';
import type { ComputedRef } from 'vue';

/** The format of the paragraphs being edited in `element`, or of all of them; it follows the caret. */
export function useLiveParagraphStyle(
	element: () => PptxElement | null | undefined,
): ComputedRef<TextStyle | undefined> {
	const paragraphs = createLiveParagraphs();
	const moved = shallowRef(0);
	let stop: (() => void) | undefined;
	onMounted(() => {
		stop = paragraphs.subscribe(() => {
			moved.value += 1;
		});
	});
	onBeforeUnmount(() => stop?.());
	return computed(() => {
		void moved.value;
		return paragraphs.style(element());
	});
}
