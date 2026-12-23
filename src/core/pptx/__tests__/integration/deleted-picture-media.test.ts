import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { createLayout } from '../../core/builders/sdk/layout-operations';
import { renameLayout } from '../../core/builders/sdk/master-layout-crud-layout';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';

const DECK = resolve(__dirname, '../fixtures/e2e/accessibility-images.pptx');
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jHuoAAAAASUVORK5CYII=';
const box = { x: 0, y: 0, width: 10, height: 10 };

/** Two pictures on one slide that show the same part, `ppt/media/image1.png`. */
async function open() {
	const bytes = readFileSync(DECK);
	const handler = new PptxHandler();
	const data = await handler.load(new Uint8Array(bytes).buffer);
	const { slides } = data;
	const media = async (by = handler): Promise<string[]> => {
		const saved = await by.save(slides);
		const zip = await JSZip.loadAsync(saved);
		return Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/'));
	};
	return { handler, data, slides, slide: slides[0]!, media };
}

/** The pictures that the first slide of a saved file shows, as the bytes they have there. */
async function shownPictures(saved: Uint8Array): Promise<(string | undefined)[]> {
	const { slides } = await new PptxHandler().load(saved.slice().buffer, {
		eagerDecodeImages: true,
		preferDataUrls: true,
	});
	return slides[0]!.elements
		.filter(({ type }) => type === 'picture')
		.map((element) => (element as { imageData?: string }).imageData);
}

const own = (elements: PptxElement[]) => elements.filter(({ type }) => type !== 'picture');

describe('pictures that a saved file no longer shows', () => {
	it('leaves out a deleted picture once nothing shows it, and has it again after an undo', async () => {
		const { handler, slides, slide, media } = await open();
		const { elements } = slide;
		expect(await media()).toEqual(['ppt/media/image1.png']);
		slide.elements = elements.slice(0, -1);
		expect(await media()).toEqual(['ppt/media/image1.png']);
		slide.elements = own(elements);
		expect(await media()).toEqual([]);
		// The slide is not written again by this save.
		expect(await media()).toEqual([]);

		slide.elements = elements;
		const undone = await shownPictures(await handler.save(slides));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
	});

	it('has a deleted picture again when the deck was opened anew before the undo', async () => {
		const { handler, data, slides, slide, media } = await open();
		const { elements } = slide;
		slide.elements = own(elements);
		// Slide Master commands save the deck and open it in another handler; the slides stay.
		const inserted = await createLayout(handler, data, { name: 'Mine', type: 'blank' });
		const layout = inserted.data.slideMasters![0]!.layouts![0]!.path;
		const renamed = await renameLayout(
			inserted.handler,
			{ ...inserted.data, slides },
			layout,
			'Yours',
		);
		if (!renamed.ok) throw new Error(renamed.reason);
		expect(await media(renamed.handler)).toEqual([]);
		slide.elements = elements;
		const undone = await shownPictures(await renamed.handler.save(slides));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
	});

	it('has the pictures of a deleted slide again when the deck was opened anew', async () => {
		const { handler, data, slides, slide, media } = await open();
		const before = [...slides];
		const copy = { ...slide, id: 'copy', rId: '', slideNumber: 2, elements: own(slide.elements) };
		data.slides = [...slides.slice(1), copy];
		const { handler: next } = await createLayout(handler, data, { name: 'Mine', type: 'blank' });
		const undone = await shownPictures(await next.save(before));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
		expect(await media(next)).toEqual(['ppt/media/image1.png']);
	});

	it('keeps a deleted picture in a file saved from a shared session', async () => {
		const { handler, slides, slide, media } = await open();
		slide.elements = own(slide.elements);
		const saved = await JSZip.loadAsync(await handler.save(slides, { sharedSession: true }));
		expect(saved.file('ppt/media/image1.png')).not.toBeNull();
		// Outside the session the next save leaves it out.
		expect(await media()).toEqual([]);
	});

	it('leaves out a picture whose insertion was undone after a save', async () => {
		const { slide, media } = await open();
		const { elements } = slide;
		slide.elements = [
			...elements,
			{ ...box, id: 'new', type: 'picture', imageData: PNG } as PptxElement,
		];
		expect(await media()).toEqual(['ppt/media/image1.png', 'ppt/media/image2.png']);
		slide.elements = elements;
		expect(await media()).toEqual(['ppt/media/image1.png']);
	});

	it('leaves out a picture fill that was undone after a save', async () => {
		const { slide, media } = await open();
		const shape = (shapeStyle: Record<string, unknown>) =>
			({ ...box, id: 'filled', type: 'shape', shapeType: 'rect', shapeStyle }) as PptxElement;
		const { elements } = slide;
		slide.elements = [...elements, shape({ fillMode: 'image', fillImageUrl: PNG })];
		expect(await media()).toHaveLength(2);
		slide.elements = [...elements, shape({ fillMode: 'solid', fillColor: '#ff0000' })];
		expect(await media()).toEqual(['ppt/media/image1.png']);
	});

	it('leaves out the pictures of a deleted slide, unless another slide shows them', async () => {
		const { slides, slide, media } = await open();
		const copy: PptxSlide = {
			...slide,
			id: 'copy',
			rId: '',
			slideNumber: 2,
			sourceSlideId: slide.id,
			elements: slide.elements.map((element) => ({ ...element })),
		};
		slides.push(copy);
		expect(await media()).toContain('ppt/media/image1.png');
		slides.shift();
		expect((await media()).length).toBeGreaterThan(0);
		copy.elements = own(copy.elements);
		expect(await media()).toEqual([]);
	});
});
