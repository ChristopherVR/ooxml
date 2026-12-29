import { describe, expect, it } from 'vitest';
import type { PptxImageLikeElement } from '../types';
import { changedPictureFrame } from './picture-edits';

const picture = (width: number, height: number, crop = 0): PptxImageLikeElement => ({
	id: 'p',
	type: 'image',
	x: 100,
	y: 100,
	width,
	height,
	...(crop && { cropLeft: crop }),
});

// The expectations are PowerPoint 16's (PictureChangeFromClipboard), in proportion.
describe('changedPictureFrame', () => {
	it('keeps the new picture’s shape inside an uncropped frame, centred', () => {
		expect(changedPictureFrame(picture(200, 200), { width: 3, height: 1 })).toEqual({
			x: 100,
			y: 100 + (200 - 200 / 3) / 2,
			width: 200,
			height: 200 / 3,
		});
		expect(changedPictureFrame(picture(450, 300), { width: 400, height: 3000 })).toEqual({
			x: 305,
			y: 100,
			width: 40,
			height: 300,
		});
		expect(changedPictureFrame(picture(300, 200), { width: 3, height: 2 })).toEqual({});
	});

	it('fills a cropped frame, cropping the new picture evenly', () => {
		const square = changedPictureFrame(picture(300, 300, 0.25), { width: 3, height: 2 });
		expect(square.cropLeft).toBeCloseTo(1 / 6);
		expect(square.cropRight).toBeCloseTo(1 / 6);
		expect(square.cropTop).toBe(0);
		expect(square).not.toHaveProperty('width');
		const wide = changedPictureFrame(picture(300, 100, 0.25), { width: 400, height: 3000 });
		expect(wide.cropTop).toBeCloseTo(0.4778, 3);
		expect(wide.cropBottom).toBeCloseTo(0.4778, 3);
		expect(changedPictureFrame(picture(300, 200, 0.5), { width: 3, height: 2 })).toEqual({
			cropLeft: 0,
			cropRight: 0,
			cropTop: 0,
			cropBottom: 0,
		});
	});
});
