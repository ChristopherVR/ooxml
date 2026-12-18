import { PptxHandler, type PptxHandlerLoadOptions, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { mergePresentation } from '../../core/builders/sdk/merge-operations';
import {
	asDoc,
	backgroundDeck,
	factories,
	joinRoom,
	otherPixel,
	pictureDeck,
	pixel,
} from '../../__tests__/helpers/package-collaboration';
import { packagePictureView, preparePackageSlides } from './collaboration-package';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { readSlidesFromYDoc, YDOC_SLIDES_KEY } from './collaboration-sync';

const dataUrls = { eagerDecodeImages: true, preferDataUrls: true };
const sources: [string, PptxHandlerLoadOptions][] = [
	['lazy blob', {}],
	['eager blob', { eagerDecodeImages: true }],
	['lazy data', { preferDataUrls: true }],
	['eager data', dataUrls],
];
const pictureOf = (slide: PptxSlide) =>
	slide.elements.find((el) => el.type === 'picture' || el.type === 'image')?.imageData;
const backgroundOf = (slide: PptxSlide) => slide.backgroundImage;
const decks = {
	picture: { make: pictureDeck, shown: pictureOf },
	background: {
		make: async (image: string) =>
			(await backgroundDeck(1, image)).generateAsync({ type: 'uint8array' }),
		shown: backgroundOf,
	},
};

/** Display `slides` the way a host with the target package does. */
async function shown(slides: PptxSlide[], handler: PptxHandler) {
	const paths = [...packagePictureView(slides).missing];
	const urls = new Map(
		await Promise.all(paths.map(async (p) => [p, await handler.getImageData(p)] as const)),
	);
	return packagePictureView(slides, urls).display;
}

describe('package backed collaboration with slides from another deck', () => {
	// Both decks name their picture ppt/media/image1.png, and the merge keeps the source paths.
	describe.each(Object.entries(decks))('a merged %s', (_, deck) => {
		it.each(sources)(
			'is never seeded as the target part of the same name (%s source)',
			async (mode, options) => {
				const target = await deck.make(pixel);
				const a = new PptxHandler(),
					b = new PptxHandler();
				const doc = new Y.Doc(),
					join = new Y.Doc();
				try {
					const data = await a.load(target.slice().buffer, dataUrls);
					const source = await b.load((await deck.make(otherPixel)).slice().buffer, options);
					mergePresentation(data, source);
					const seed = preparePackageSlides(data.slides, target, 1 << 20);
					// Only data URLs carry the merged picture into the room. A lazy picture has only a path,
					// and the other handler's object URL means nothing here.
					const carried =
						mode === 'eager data' || (deck.shown === backgroundOf && mode === 'lazy data');
					if (!carried) {
						expect(seed).toBe('unsupported-media');
						return;
					}
					if (typeof seed === 'string') throw Error(seed);
					const room = joinRoom(seed, doc, join).slides;
					expect((await shown(room, a)).map(deck.shown)).toEqual([pixel, otherPixel]);
				} finally {
					a.dispose();
					b.dispose();
					doc.destroy();
					join.destroy();
				}
			},
		);

		it('merged into a live room waits for its own upload, not the target part', async () => {
			const target = await deck.make(pixel);
			const a = new PptxHandler(),
				b = new PptxHandler();
			const doc = new Y.Doc(),
				join = new Y.Doc();
			try {
				const data = await a.load(target.slice().buffer, { eagerDecodeImages: true });
				const seed = preparePackageSlides(data.slides, target, 0);
				if (typeof seed === 'string') throw Error(seed);
				const edit = { ...data, slides: joinRoom(seed, doc, join).slides };
				mergePresentation(
					edit,
					await b.load((await deck.make(otherPixel)).slice().buffer, { eagerDecodeImages: true }),
				);
				reconcileSlidesInYDoc(edit.slides, asDoc(join), factories);
				// A peer without the upload yet reads the token the room stores.
				const stored = join.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(1);
				const merged = readSlidesFromYDoc(asDoc(join))[1]!;
				const pending =
					deck.shown === backgroundOf
						? { ...merged, backgroundImage: stored.get('backgroundImage') as string }
						: {
								...merged,
								elements: merged.elements.map((el) => ({
									...el,
									imageData: (stored.get('elements') as Y.Array<Y.Map<unknown>>)
										.get(0)
										.get('imageData') as string,
								})),
							};
				expect(deck.shown(pending)).toMatch(/^ooxml-media:/u);
				const view = await shown([pending], a);
				expect(deck.shown(view[0]!)).toBe(deck.shown(pending));
			} finally {
				a.dispose();
				b.dispose();
				doc.destroy();
				join.destroy();
			}
		});
	});
});
