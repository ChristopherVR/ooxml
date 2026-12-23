import { computed, effect, signal } from '@angular/core';
import { createPackageSlideDisplay, resolveCollaborationConfig } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import type { LoadContentService } from './load-content.service';
import type { CollaborationInput } from './types';

/** Angular signal wiring shared by the full viewer and the stock building blocks. */
export function packageSlideDisplay(
	loader: LoadContentService,
	getConfig: () => CollaborationInput | undefined,
	getSlides: () => readonly PptxSlide[],
) {
	const source = computed(() => [...getSlides()]);
	const handler = computed(() => {
		const config = resolveCollaborationConfig(getConfig());
		return config?.externalSession &&
			config.packageBackedMedia &&
			!loader.loading() &&
			!loader.error() &&
			loader.parsedData()
			? loader.getHandler()
			: null;
	});
	const display = computed(() => {
		const current = handler();
		return current ? createPackageSlideDisplay(current) : null;
	});
	const revision = signal(0);
	effect((onCleanup) => {
		const unwatch = display()?.watch(source(), () => revision.update((value) => value + 1));
		if (unwatch) onCleanup(unwatch);
	});
	return {
		slides: computed(() => {
			revision();
			return display()?.read(source());
		}),
		project: (slides: PptxSlide[]) => {
			revision();
			return display()?.project(slides) ?? slides;
		},
	};
}
