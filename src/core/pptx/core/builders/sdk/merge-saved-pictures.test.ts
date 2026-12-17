import { describe, expect, it } from 'vitest';
import { handleMerge } from '../../../cli/commands';
import { renameFixtureParts } from '../../../__tests__/helpers/rename-package-parts';
import { PptxHandler } from '../../PptxHandler';
import { mergePresentation } from './merge-operations';
import { Presentation } from './Presentation';
import { PresentationBuilder } from './PresentationBuilder';

const pixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const otherPixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';

/** A one-slide deck with one picture showing `image`. */
async function pictureDeck(image: string): Promise<Uint8Array> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').addImage(image, { x: 10, y: 10, width: 100, height: 100 });
	const bytes = await handler.save([slide.build()]);
	handler.dispose();
	return new Uint8Array(bytes);
}

/** A target picture deck, and a source deck whose picture is `ppt/media/photo.png`. */
async function decks() {
	const target = await pictureDeck(pixel);
	const source = await renameFixtureParts(
		await pictureDeck(otherPixel),
		new Map([['ppt/media/image1.png', 'ppt/media/photo.png']]),
	);
	return { target, source };
}

async function handlerMerge(target: Uint8Array, source: Uint8Array) {
	const a = new PptxHandler(),
		b = new PptxHandler();
	try {
		const data = await a.load(target.slice().buffer, { eagerDecodeImages: true });
		mergePresentation(data, await b.load(source.slice().buffer, { eagerDecodeImages: true }));
		return await a.save(data.slides);
	} finally {
		a.dispose();
		b.dispose();
	}
}

describe('saving a merge whose pictures stay in the source package', () => {
	// The merged picture's relationship id is also used by the target slide of the same name, so
	// the save must not quietly write the target's picture in its place.
	it.each([
		[
			'the CLI merge',
			async (t: Uint8Array, s: Uint8Array) => (await handleMerge(t, s)).outputBytes,
		],
		[
			'Presentation.merge',
			async (t: Uint8Array, s: Uint8Array) => {
				const target = await Presentation.load(t.slice().buffer);
				target.merge(await Presentation.load(s.slice().buffer));
				return target.save();
			},
		],
		['a handler with object URLs', handlerMerge],
	])('reports the missing picture part through %s', async (_, merge) => {
		const { target, source } = await decks();
		await expect(merge(target, source)).rejects.toThrow(
			"missing local image part 'ppt/media/photo.png'",
		);
	});
});
