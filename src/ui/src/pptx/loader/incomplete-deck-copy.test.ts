import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import type { DocumentStorage } from '../export/presentation-save';
import { pendingSlide } from '../render/controller/progressive-deck-controller';
import { saveIncompleteDeckCopy } from './incomplete-deck-copy';

afterEach(() => vi.restoreAllMocks());

const TOTAL = 3;

/** A deck of three slides whose load stops at the last one, as a viewer holds it then. */
async function failedDeck() {
	const { handler: builder, createSlide } = await PptxHandler.create({
		title: 'Talk',
		initialSlideCount: 0,
	});
	const bytes = await builder.save(
		Array.from({ length: TOTAL }, (_, index) =>
			createSlide('Blank')
				.addText(`Slide ${index + 1}`, { x: 50, y: 50, width: 400, height: 60 })
				.build(),
		),
	);
	builder.dispose();
	const handler = new PptxHandler();
	const slides: PptxSlide[] = [];
	await handler
		.load(bytes.slice().buffer as ArrayBuffer, {
			editableSlides: true,
			onSlideLoaded({ slide, index, outline }) {
				if (index < TOTAL - 1) {
					slides.push(slide as PptxSlide);
					return;
				}
				slides.push(pendingSlide(index, outline!.slides[index]!));
				throw new Error('The last slide is damaged.');
			},
		})
		.catch(() => undefined);
	const save = vi.fn<DocumentStorage['save']>(async () => undefined);
	const storage: DocumentStorage = { save };
	return { handler, slides, storage, save };
}

it('writes the loaded slides under another name, with no reference to the missing ones', async () => {
	const { handler, slides, storage, save } = await failedDeck();
	slides[0] = { ...slides[0]!, backgroundColor: '#123456' };
	const result = await saveIncompleteDeckCopy(handler, {
		slides,
		settings: {
			sections: [{ id: 'a', name: 'All', slideIds: slides.map((slide) => slide.slideId!) }],
			customShows: [{ id: '1', name: 'All', slideRIds: slides.map((slide) => slide.rId) }],
		},
		sourceName: 'C:/talks/talk.pptx',
		storage,
	});
	expect(result).toEqual({ fileName: 'talk-incomplete.pptx', slides: 2 });
	const [bytes, meta] = save.mock.calls[0]!;
	expect(meta).toMatchObject({ keepOriginal: true, reason: 'saveAs' });
	const reader = new PptxHandler();
	const copy = await reader.load(bytes.slice().buffer as ArrayBuffer);
	expect(copy.slides).toHaveLength(2);
	expect(copy.slides[0]!.backgroundColor?.toLowerCase()).toBe('#123456');
	expect(copy.sections?.[0]?.slideIds).toHaveLength(2);
	expect(copy.customShows?.[0]?.slideRIds).toHaveLength(2);
	reader.dispose();
	handler.dispose();
});

it('delivers nothing when the copy does not open, or no slide has loaded', async () => {
	const { handler, slides, storage, save } = await failedDeck();
	const copy = { slides, settings: {}, sourceName: 'talk.pptx', storage };
	vi.spyOn(PptxHandler.prototype, 'load').mockRejectedValueOnce(new Error('Not a deck.'));
	await expect(saveIncompleteDeckCopy(handler, copy)).rejects.toThrow('Not a deck.');
	await expect(
		saveIncompleteDeckCopy(handler, { ...copy, slides: slides.slice(-1) }),
	).rejects.toThrow(/No slide/u);
	expect(save).not.toHaveBeenCalled();
	handler.dispose();
});
