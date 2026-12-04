import { EDITOR_CHROME_CSS, observeEditorChromeState } from 'ooxml-ui/pptx';
import { defineComponent, h, onBeforeUnmount, onMounted, ref } from 'vue';

/** The shared chrome sheet, plus the observer that writes the state attributes it selects on. */
export default defineComponent({
	name: 'EditorChromeStyle',
	setup: () => {
		const style = ref<HTMLStyleElement | null>(null);
		let stop: (() => void) | undefined;
		onMounted(() => {
			if (style.value) {
				stop = observeEditorChromeState(style.value);
			}
		});
		onBeforeUnmount(() => stop?.());
		return () => h('style', { ref: style, 'data-pptx-editor-styles': '' }, EDITOR_CHROME_CSS);
	},
});
