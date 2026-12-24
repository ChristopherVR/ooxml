/** The pictures, media and sounds of a newer version, shown by the URLs the open deck has for them. */
import type { ParsedTableStyleMap, PptxData, PptxHandler, PptxSlide } from 'ooxml-core/pptx';
import { createPartLookup } from 'ooxml-core/pptx/editor/live';

import {
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
} from '../loader/lazy-image-resolution';
import { resolveImageUrls } from '../loader/resolve-image-urls';
import { resolveMediaUrls } from '../loader/resolve-media-urls';

export interface VersionResources {
	/** `VersionInput.resolve`: what a viewer does for the slides of a deck that it opens. */
	resolve(handler: PptxHandler, slides: PptxSlide[]): Promise<PptxSlide[]>;
	tableStyles(handler: PptxHandler, data: PptxData): Promise<ParsedTableStyleMap | undefined>;
	/** The URLs by part for the deck that `handler` read, and those of them that are new. */
	media(handler: PptxHandler): { urls: ReadonlyMap<string, string>; created: readonly string[] };
	/** Lets go of the URLs made for every other handler, or for all of them. */
	release(kept?: PptxHandler): void;
}

export function createVersionResources(
	open: PptxHandler,
	urls: ReadonlyMap<string, string>,
): VersionResources {
	const lookup = createPartLookup(open, urls);
	const made = new Map<PptxHandler, { urls: Map<string, string>; created: string[] }>();
	return {
		async resolve(handler, slides) {
			const created: string[] = [];
			const own = { urls: new Map<string, string>(), created };
			made.set(handler, own);
			own.urls = await resolveMediaUrls(handler, slides, created, lookup(handler));
			const picture = (path: string) => handler.getImageData(path);
			const withPictures = await resolveImageUrls(handler, slides);
			const withCells = await resolveTableCellImageUrls(withPictures, picture);
			return resolveTextFillBlipUrls(withCells, picture);
		},
		tableStyles: (handler, { tableStyleMap }) =>
			resolveTableStyleImageUrls(tableStyleMap, (path) => handler.getImageData(path)),
		media: (handler) => made.get(handler) ?? { urls: new Map(), created: [] },
		release(kept) {
			for (const [handler, { created }] of made)
				if (handler !== kept) for (const url of created) URL.revokeObjectURL(url);
			made.clear();
		},
	};
}
