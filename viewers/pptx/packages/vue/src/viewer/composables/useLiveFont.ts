import { createLiveFont } from 'ooxml-ui/pptx';
import type { HomeFont, HomeFontSubject } from 'ooxml-ui/pptx';
import { computed, onBeforeUnmount, onMounted, shallowRef } from 'vue';
import type { ComputedRef } from 'vue';

/** The font the Home tab shows for `subject`; it follows the caret. */
export function useLiveFont(subject: () => HomeFontSubject): ComputedRef<HomeFont> {
	const font = createLiveFont();
	const moved = shallowRef(0);
	let stop: (() => void) | undefined;
	onMounted(() => {
		stop = font.subscribe(() => {
			moved.value += 1;
		});
	});
	onBeforeUnmount(() => stop?.());
	return computed(() => {
		void moved.value;
		return font.read(subject());
	});
}
