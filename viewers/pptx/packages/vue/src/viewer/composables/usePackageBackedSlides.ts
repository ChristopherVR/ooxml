import { createPackageSlideDisplay } from 'ooxml-ui/pptx';
import type { PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { computed, shallowRef, watchEffect } from 'vue';

/** Subscribe the canvas and rail to a paint-only view of the current backing package. */
export function usePackageBackedSlides(
	getSlides: () => PptxSlide[],
	getHandler: () => Pick<PptxHandler, 'getImageData'> | null | undefined,
) {
	const display = computed(() => {
		const handler = getHandler();
		return handler ? createPackageSlideDisplay(handler) : null;
	});
	const revision = shallowRef(0);
	watchEffect((onCleanup) => {
		const unwatch = display.value?.watch(getSlides(), () => revision.value++);
		if (unwatch) onCleanup(unwatch);
	});
	return computed(() => {
		void revision.value;
		const slides = getSlides();
		return display.value?.read(slides) ?? slides;
	});
}
