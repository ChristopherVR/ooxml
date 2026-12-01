import { describe, expect, it } from 'vitest';

import { pictureResampleScale } from './picture-compression';

const photo = { width: 4000, height: 3000 };
const uncropped = [0, 0, 0, 0] as const;

describe('pictureResampleScale', () => {
	it('targets ppi pixels per inch of the displayed size', () => {
		// 4 in by 3 in at 96 ppi: 384 by 288 pixels.
		const scale = pictureResampleScale(photo, {
			width: 384,
			height: 288,
			ppi: 96,
			crop: uncropped,
		});
		expect(scale).toBe(0.096);
		expect([photo.width * scale, photo.height * scale]).toEqual([384, 288]);
	});

	it('measures the pixels behind the visible region of a cropped picture', () => {
		// Half of the width is cropped away, so the visible half needs 384 pixels.
		const scale = pictureResampleScale(photo, {
			width: 384,
			height: 576,
			ppi: 96,
			crop: [0.25, 0, 0.25, 0],
		});
		expect(scale).toBe(0.192);
	});

	it('keeps the axis that needs more pixels and never upscales', () => {
		expect(
			pictureResampleScale(photo, { width: 384, height: 1440, ppi: 96, crop: uncropped }),
		).toBe(0.48);
		expect(
			pictureResampleScale(
				{ width: 200, height: 150 },
				{
					width: 384,
					height: 288,
					ppi: 96,
					crop: uncropped,
				},
			),
		).toBe(1);
	});
});
