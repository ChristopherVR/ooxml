/**
 * `loadSlideThumbnail`: from a file's bytes to the inputs of one `SlideThumbnail`, parsing only
 * that slide (`PptxHandlerLoadOptions.slideIndices`), for a host that shows a file card or list
 * thumbnail without opening the deck.
 *
 * @module render/load-slide-thumbnail
 */
import type {
	ParsedTableStyleMap,
	PptxCustomProperty,
	PptxElement,
	PptxEmbeddedFont,
	PptxHandlerLoadOptions,
	PptxHeaderFooter,
	PptxSlide,
	PptxTheme,
} from 'ooxml-core/pptx';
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
import type { CanvasSize } from '../types';
import { createEmbeddedFontsSheet } from './embedded-fonts-sheet';
import { resampleSlidePictures } from './resample-slide-pictures';
import { buildSlidesPaneFieldContext, buildSlidesPaneTableStyleContext } from './slides-pane-model';
import { partitionTemplateElements } from './template-editing';
import type { FieldSubstitutionContext } from './text-field-substitution';

/** Options of {@link loadSlideThumbnail}. */
export interface LoadSlideThumbnailOptions extends Pick<
	PptxHandlerLoadOptions,
	'limits' | 'allowExternalImages'
> {
	/** Zero-based position of the slide in the deck. Default 0. */
	slideIndex?: number;
	/**
	 * Resample every picture the thumbnail draws to at most this many pixels per inch of its
	 * displayed size on the slide, as Compress Pictures measures it (the pixels behind the region
	 * the crop leaves visible), so a large photo is not decoded at full size for a small card. Pictures
	 * already within it, tiles, SVG and anything that is not a PNG or JPEG the picture worker can
	 * open keep their original bytes; nothing is upscaled. Omitted: every picture keeps its
	 * original bytes. A card `w` CSS px wide on a slide `W` inches wide, at device pixel ratio `d`,
	 * needs about `w * d / W` (320 px, 13.33 in, DPR 2: 48).
	 */
	ppi?: number;
	/**
	 * The document the slide's embedded fonts are registered in as `@font-face` rules, as the
	 * viewer registers them. Default: the global `document`, when there is one.
	 */
	document?: Document;
}

/**
 * One slide ready to draw, as the viewer's slides pane draws it: the slide's own elements with
 * their pictures resolved, its inherited layout and master elements apart, and the deck-wide
 * values every binding's `SlideThumbnail` takes. Call `dispose()` when the thumbnail goes away.
 */
export interface LoadedSlideThumbnail {
	/** The slide, without its template elements. */
	slide: PptxSlide;
	/** The slide's inherited layout and master elements, drawn beneath its own. */
	templateElements: PptxElement[];
	/** The deck's slide size in CSS px. */
	canvasSize: CanvasSize;
	/** Media and poster URLs by package path, for video and audio elements. */
	mediaDataUrls: Map<string, string>;
	/** The deck-wide field context of the slides pane (each thumbnail adds its own slide). */
	fieldContext: FieldSubstitutionContext;
	/** The slides pane's table style context, `undefined` without a theme or table styles. */
	tableStyleContext:
		| { theme: PptxTheme | undefined; tableStyleMap: ParsedTableStyleMap | undefined }
		| undefined;
	/** The sources of `fieldContext` and `tableStyleContext`, for bindings that take them. */
	headerFooter: PptxHeaderFooter;
	customProperties: PptxCustomProperty[];
	firstSlideNumber: number | undefined;
	theme: PptxTheme | undefined;
	tableStyleMap: ParsedTableStyleMap | undefined;
	/** The deck's embedded fonts, registered (and loaded) in `document` as the viewer does. */
	embeddedFonts: PptxEmbeddedFont[];
	/** The number of slides in the deck. */
	slideCount: number;
	/** Release the parsed package, its Blob URLs (resampled ones too) and the fonts. Idempotent. */
	dispose(): void;
}

let fontSheetCount = 0;

/**
 * Load slide `slideIndex` of a `.pptx` (or `.ppt`) file for a `SlideThumbnail`, parsing only that
 * slide and the layout, master and theme it is drawn from. Pictures, table and text picture
 * fills and media are resolved as the viewer resolves them, and the deck's embedded fonts are
 * registered in `document`, so the thumbnail looks like the one in the viewer's slides pane.
 * Webfonts the viewer downloads for missing families are not requested. With `ppi`, its pictures
 * are resampled first, off the main thread, one at a time across every thumbnail loading at once.
 *
 * Rejects with a `RangeError` when the deck has no slide at `slideIndex` or `ppi` is not a
 * positive number, and with the load's error (`limits`, a corrupt or encrypted file) otherwise;
 * nothing is left to dispose then.
 */
export async function loadSlideThumbnail(
	bytes: ArrayBuffer | Uint8Array,
	options: LoadSlideThumbnailOptions = {},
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
		const buffer =
			bytes instanceof Uint8Array
				? bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
				: bytes;
		const data = await handler.load(buffer as ArrayBuffer, {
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
