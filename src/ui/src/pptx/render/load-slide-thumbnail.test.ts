import { readFile } from 'node:fs/promises';

import { PptxHandler, ShapeBuilder } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { loadPresentation } from '../dom/load-presentation';
import { deriveSlideFieldContext } from './field-context';
import { partitionTemplateElements } from './template-editing';
import { loadSlideThumbnail } from './load-slide-thumbnail';

/** `value` as JSON with each Blob URL blanked: every handler mints its own. */
function withoutBlobUrls(value: unknown): string {
	return JSON.stringify(value).replace(/blob:[^"]+/gu, 'blob:');
}

/** Three slides, numbered from 4, each with one text box naming it. */
async function numberedDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 3, firstSlideNumber: 4 });
	data.slides.forEach((slide, index) => {
		slide.elements = [
			ShapeBuilder.create('rect')
				.text(`Slide ${index + 1}`)
				.build(),
		];
		slide.isDirty = true;
	});
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

describe('loadSlideThumbnail', () => {
	it('gives the slide and template elements the viewer pipeline gives for that slide', async () => {
		const bytes = await readFile(
			new URL(
				'../../../../core/pptx/__tests__/fixtures/embedded-assets-sample.pptx',
				import.meta.url,
			),
		);
		const viewer = await loadPresentation(Uint8Array.from(bytes).buffer);
		const { slides, templateElementsBySlideId } = partitionTemplateElements(viewer.slides);
		for (const slideIndex of [0, 2]) {
			const thumbnail = await loadSlideThumbnail(bytes, { slideIndex });
			expect(withoutBlobUrls(thumbnail.slide)).toBe(withoutBlobUrls(slides[slideIndex]));
			expect(withoutBlobUrls(thumbnail.templateElements)).toBe(
				withoutBlobUrls(templateElementsBySlideId[thumbnail.slide.id] ?? []),
			);
			expect(thumbnail.canvasSize).toEqual(viewer.canvasSize);
			expect(thumbnail.slideCount).toBe(3);
			thumbnail.dispose();
		}
		viewer.handler.dispose();
	});

	it('parses only the slide, numbers its fields from its place and rejects a slide it lacks', async () => {
		const bytes = await numberedDeck();
		const load = vi.spyOn(PptxHandler.prototype, 'load');
		let thumbnail: Awaited<ReturnType<typeof loadSlideThumbnail>>;
		let parsed: unknown;
		try {
			thumbnail = await loadSlideThumbnail(bytes, { slideIndex: 2 });
			parsed = await load.mock.results[0]?.value;
		} finally {
			load.mockRestore();
		}
		// Only that slide was parsed.
		expect(parsed).toMatchObject({ totalSlideCount: 3, slides: [{ id: thumbnail.slide.id }] });
		expect(thumbnail.slideCount).toBe(3);
		expect(
			thumbnail.slide.elements.map((element) => ('text' in element ? element.text : '')),
		).toEqual(['Slide 3']);
		expect(deriveSlideFieldContext(thumbnail.fieldContext, thumbnail.slide)).toMatchObject({
			slideNumber: 3,
			firstSlideNumber: 4,
		});
		thumbnail.dispose();
		thumbnail.dispose();
		await expect(loadSlideThumbnail(bytes, { slideIndex: 3 })).rejects.toThrow(RangeError);
	});
});
