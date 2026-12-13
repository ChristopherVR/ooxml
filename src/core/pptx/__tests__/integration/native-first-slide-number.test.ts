import { readFile } from 'node:fs/promises';
import { it, expect } from 'vitest';

import { PptxHandler } from '../../index';

it('changes a native first slide number to zero or 9999 without resizing or changing the slides', async () => {
	const fixture = new URL('./fixtures/native-first-slide-number.pptx', import.meta.url);
	const file = new Uint8Array(await readFile(fixture)).buffer;

	for (const expected of [0, 9999]) {
		const writer = new PptxHandler();
		const reader = new PptxHandler();
		try {
			const before = await writer.load(file);
			expect(before.firstSlideNumber).toBe(7);
			expect(before.slides).toHaveLength(3);

			const after = await reader.load(
				await writer.save(before.slides, { firstSlideNumber: expected }),
			);
			expect(after.firstSlideNumber).toBe(expected);
			expect([before.width, before.height]).toEqual([1280, 720]);
			expect([after.width, after.height]).toEqual([before.width, before.height]);
			expect(after.slides.map((slide) => slide.id)).toEqual(before.slides.map((slide) => slide.id));
		} finally {
			writer.dispose();
			reader.dispose();
		}
	}
});
