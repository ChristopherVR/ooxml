import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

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
	const { slides } = await handler.load(new Uint8Array(bytes).buffer);
	const media = async (): Promise<string[]> => {
		const saved = await handler.save(slides);
		const zip = await JSZip.loadAsync(saved);
		return Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/'));
	};
	return { handler, slides, slide: slides[0]!, media };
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
		const undone = await handler.save(slides);
		const again = await new PptxHandler().load(undone.slice().buffer, { eagerDecodeImages: true });
		for (const element of again.slides[0]!.elements.filter(({ type }) => type === 'picture')) {
			expect((element as { imageData?: string }).imageData).toMatch(/^data:image\/png;base64,./u);
		}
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
