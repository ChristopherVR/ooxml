import { createLiveCharacters } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { computed, onBeforeUnmount, onMounted, shallowRef } from 'vue';
import type { ComputedRef } from 'vue';

/** The format of the words that were selected in `element` when the user went to the Format pane, or of all of it. */
export function useLiveCharacterStyle(
	element: () => PptxElement | null | undefined,
): ComputedRef<TextStyle | undefined> {
	const characters = createLiveCharacters();
	const moved = shallowRef(0);
	let stop: (() => void) | undefined;
	onMounted(() => {
		stop = characters.subscribe(() => {
			moved.value += 1;
		});
	});
	onBeforeUnmount(() => stop?.());
	return computed(() => {
		void moved.value;
		return characters.style(element());
	});
}
