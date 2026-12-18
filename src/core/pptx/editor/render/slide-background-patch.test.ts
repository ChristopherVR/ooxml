import { describe, expect, it } from 'vitest';

import {
	clearBackgroundPatch,
	imageBackgroundPatch,
	mergeSlidePatch,
	solidBackgroundPatch,
} from './slide-background-patch';
import type { PptxSlide } from 'ooxml-core/pptx';

describe('slide background patches', () => {
	it('solid fill clears the layers that would paint over the colour', () => {
		expect(solidBackgroundPatch('#112233')).toStrictEqual({
			backgroundColor: '#112233',
			backgroundImage: undefined,
			backgroundImagePath: undefined,
			backgroundGradient: undefined,
			backgroundPattern: undefined,
		});
	});

	it('picture fill replaces gradient and pattern but keeps the fallback colour', () => {
		const patch = imageBackgroundPatch('data:image/png;base64,AAAA');
		expect(patch).toStrictEqual({
			backgroundImage: 'data:image/png;base64,AAAA',
			backgroundImagePath: undefined,
			backgroundGradient: undefined,
			backgroundPattern: undefined,
		});
		expect('backgroundColor' in patch).toBeFalsy();
	});

	it('clear removes every slide-level facet', () => {
		expect(clearBackgroundPatch()).toStrictEqual({
			backgroundColor: undefined,
			backgroundImage: undefined,
			backgroundImagePath: undefined,
			backgroundGradient: undefined,
			backgroundPattern: undefined,
		});
	});

	it('drops the loaded picture path when a patch sets or removes the picture', () => {
		const slide = {
			id: 's',
			elements: [],
			backgroundImage: 'blob:loaded',
			backgroundImagePath: 'ppt/media/image1.png',
		} as unknown as PptxSlide;
		for (const backgroundImage of [undefined, 'data:image/png;base64,AAAA']) {
			const next = mergeSlidePatch(slide, { backgroundImage });
			expect(next).not.toHaveProperty('backgroundImagePath');
			expect(next.backgroundImage).toBe(backgroundImage);
		}
		// A room slide carries the path alone; removing its picture must still drop it.
		const { backgroundImage: _, ...room } = slide;
		expect(mergeSlidePatch(room, { backgroundImage: undefined })).not.toHaveProperty(
			'backgroundImagePath',
		);
		expect(mergeSlidePatch(slide, { backgroundColor: '#000000' })).toMatchObject({
			backgroundImagePath: 'ppt/media/image1.png',
		});
		expect(
			mergeSlidePatch(slide, { backgroundImage: 'blob:other', backgroundImagePath: 'ppt/x.png' }),
		).toMatchObject({ backgroundImagePath: 'ppt/x.png' });
		expect(slide.backgroundImagePath).toBe('ppt/media/image1.png');
	});
});
