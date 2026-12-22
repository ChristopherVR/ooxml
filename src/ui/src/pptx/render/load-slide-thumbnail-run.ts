/**
 * The work of {@link loadSlideThumbnail}, loaded by its first call. Import it only from
 * `load-slide-thumbnail.ts`: a static import would put it in every page.
 *
 * @module render/load-slide-thumbnail-run
 */
import { PptxHandler } from 'ooxml-core/pptx';

import { DEFAULT_CANVAS_HEIGHT, DEFAULT_CANVAS_WIDTH } from '../constants';
import {
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
} from '../loader/lazy-image-resolution';
import { createPresentationLoadResources } from '../loader/presentation-load-resources';
import { resolveImageUrls } from '../loader/resolve-image-urls';
import { resolveMediaUrls } from '../loader/resolve-media-urls';
import { createEmbeddedFontsSheet } from './embedded-fonts-sheet';
import { resampleSlidePictures } from './resample-slide-pictures';
import { buildSlidesPaneFieldContext, buildSlidesPaneTableStyleContext } from './slides-pane-model';
import { partitionTemplateElements } from './template-editing';
import type { LoadedSlideThumbnail, LoadSlideThumbnailOptions } from './load-slide-thumbnail';

let fontSheetCount = 0;

/** See {@link loadSlideThumbnail}. */
export async function runLoadSlideThumbnail(
	buffer: ArrayBuffer,
	options: LoadSlideThumbnailOptions,
): Promise<LoadedSlideThumbnail> {
	const { slideIndex = 0, ppi, document: doc = globalThis.document } = options;
	if (ppi !== undefined && !(ppi > 0 && Number.isFinite(ppi))) {
		throw new RangeError(`ppi must be a positive number, not ${ppi}.`);
	}
	const handler = new PptxHandler();
	const resources = createPresentationLoadResources(handler);
	const fonts = doc
		? createEmbeddedFontsSheet(doc, `pptx-slide-thumbnail-fonts-${++fontSheetCount}`)
		: undefined;
	const dispose = (): void => {
		fonts?.dispose();
		resources.releaseIfUncommitted();
	};
	try {
		const data = await handler.load(buffer, {
			limits: options.limits,
			allowExternalImages: options.allowExternalImages,
			slideIndices: [slideIndex],
		});
		// A `pptx-viewer-json` document is imported whole, without `totalSlideCount`.
		const slideCount = data.totalSlideCount ?? data.slides.length;
		const loaded = data.slides[data.totalSlideCount === undefined ? slideIndex : 0];
		if (!loaded) {
			throw new RangeError(`The deck has no slide ${slideIndex}: it has ${slideCount} slides.`);
		}
		const getImageData = (path: string) => handler.getImageData(path);
		const mediaDataUrls = await resolveMediaUrls(handler, [loaded], resources.blobUrls);
		const withImages = await resolveImageUrls(handler, [loaded]);
		const withCellImages = await resolveTableCellImageUrls(withImages, getImageData);
		const resolved = await resolveTextFillBlipUrls(withCellImages, getImageData);
		const tableStyleMap = await resolveTableStyleImageUrls(data.tableStyleMap, getImageData);
		const canvasSize = {
			width: data.width ?? DEFAULT_CANVAS_WIDTH,
			height: data.height ?? DEFAULT_CANVAS_HEIGHT,
		};
		const drawn =
			ppi === undefined
				? resolved
				: [await resampleSlidePictures(resolved[0]!, canvasSize, ppi, resources.blobUrls)];
		const partition = partitionTemplateElements(drawn);
		const slide = partition.slides[0]!;
		const embeddedFonts = data.embeddedFonts ?? [];
		fonts?.set(embeddedFonts);
		// Text is broken into lines as it is drawn, so its faces must have loaded first, as they
		// have by the time the viewer shows a deck.
		await Promise.allSettled(
			(fonts?.fontFamilies ?? []).map((family) => doc?.fonts?.load(`16px ${family}`)),
		);
		const headerFooter = data.headerFooter ?? {};
		const customProperties = data.customProperties ?? [];
		return {
			slide,
			templateElements: partition.templateElementsBySlideId[slide.id] ?? [],
			canvasSize,
			mediaDataUrls,
			fieldContext: buildSlidesPaneFieldContext({
				headerFooter,
				customProperties,
				firstSlideNumber: data.firstSlideNumber,
			}),
			tableStyleContext: buildSlidesPaneTableStyleContext(data.theme, tableStyleMap),
			headerFooter,
			customProperties,
			firstSlideNumber: data.firstSlideNumber,
			theme: data.theme,
			tableStyleMap,
			embeddedFonts,
			slideCount,
			dispose,
		};
	} catch (error) {
		dispose();
		throw error;
	}
}
