/**
 * The client size of a template-ref'd element, now and on every resize, through
 * the shared `observeViewportClientSize`. `{ width: 0, height: 0 }` while the
 * element is absent; observation follows the ref when the element is replaced
 * (a `v-if` branch swapping) and stops when the scope is disposed.
 */
import { observeViewportClientSize } from 'ooxml-ui/pptx';
import type { ViewportClientSize } from 'ooxml-ui/pptx';
import { shallowRef, watch } from 'vue';
import type { Ref, ShallowRef } from 'vue';

export function useElementClientSize(
	element: Ref<HTMLElement | null>,
): ShallowRef<ViewportClientSize> {
	const size = shallowRef<ViewportClientSize>({ width: 0, height: 0 });
	watch(
		element,
		(node, _previous, onCleanup) => {
			if (!node) {
				size.value = { width: 0, height: 0 };
				return;
			}
			onCleanup(
				observeViewportClientSize(node, (next) => {
					size.value = next;
				}),
			);
		},
		{ flush: 'post', immediate: true },
	);
	return size;
}
