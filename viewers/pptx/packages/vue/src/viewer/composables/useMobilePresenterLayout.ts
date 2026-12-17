/**
 * The phone presenter console's layout (shared `mobilePresenterLayout`) from
 * its measured root and slide pane: the slide fits the pane with the deck's
 * aspect ratio, across the width in portrait and within the height too in
 * landscape, where the slide sits beside the notes. It used to be drawn 640px
 * wide on any screen, so a phone cut it off.
 *
 * Bind `rootEl` and `mainEl` as template refs; `slideStyle` sizes the ink
 * capture box to the fitted slide, so ink points are fractions of the slide.
 */
import { mobilePresenterLayout } from 'ooxml-ui/pptx';
import type { CanvasSize } from 'ooxml-ui/pptx';
import { computed, ref } from 'vue';

import { useElementClientSize } from './useElementClientSize';

export function useMobilePresenterLayout(canvasSize: () => CanvasSize) {
	const rootEl = ref<HTMLElement | null>(null);
	const mainEl = ref<HTMLElement | null>(null);
	const hostSize = useElementClientSize(rootEl);
	const paneSize = useElementClientSize(mainEl);
	const layout = computed(() =>
		mobilePresenterLayout(canvasSize(), hostSize.value, paneSize.value),
	);
	const slideStyle = computed(() => ({
		width: `${layout.value.slide.width}px`,
		height: `${layout.value.slide.height}px`,
		// A stroke must not scroll the page or pull it to refresh.
		touchAction: 'none',
	}));
	return { rootEl, mainEl, layout, slideStyle };
}
