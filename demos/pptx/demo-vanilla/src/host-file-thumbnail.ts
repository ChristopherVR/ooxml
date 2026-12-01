import { loadSlideThumbnail, renderSlideThumbnail } from 'pptx-vanilla-viewer';

import {
	HOST_FILE_THUMBNAIL_LABEL,
	HOST_FILE_THUMBNAIL_STYLE,
	hostFileThumbnailOptions,
} from '../../shared/host-file-thumbnail';
import { cssText } from '../../shared/host-thumbnail-strip';

/**
 * A host's file card: slide `slideIndex` of `content`, drawn without opening the deck. The card
 * is returned at once and filled when the slide has loaded.
 */
export function createHostFileThumbnail(content: Uint8Array, slideIndex: number): HTMLElement {
	const figure = document.createElement('figure');
	figure.setAttribute('aria-label', HOST_FILE_THUMBNAIL_LABEL);
	// The thumbnail's styles are scoped under a `.pptxv` ancestor.
	figure.className = 'pptxv';
	figure.style.cssText = cssText(HOST_FILE_THUMBNAIL_STYLE);
	void loadSlideThumbnail(content, hostFileThumbnailOptions(slideIndex)).then((thumbnail) => {
		figure.dataset.slideCount = String(thumbnail.slideCount);
		figure.append(
			renderSlideThumbnail({
				document,
				slide: thumbnail.slide,
				templateElements: thumbnail.templateElements,
				canvasSize: thumbnail.canvasSize,
				mediaDataUrls: thumbnail.mediaDataUrls,
				headerFooter: thumbnail.headerFooter,
				customProperties: thumbnail.customProperties,
				firstSlideNumber: thumbnail.firstSlideNumber,
				colorScheme: thumbnail.theme?.colorScheme,
				fontScheme: thumbnail.theme?.fontScheme,
				formatScheme: thumbnail.theme?.formatScheme,
				tableStyleMap: thumbnail.tableStyleMap,
			}),
		);
	});
	return figure;
}
