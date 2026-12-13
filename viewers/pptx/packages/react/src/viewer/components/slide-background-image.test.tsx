import type { PptxSlide } from 'pptx-viewer-core';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';

import { LinkedContentScope } from './linked-content-context';
import { ReadingViewStage } from './reading-view/ReadingViewStage';
import { ScaledSlidePreview } from './ScaledSlidePreview';

const image =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAACklEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg==';
const linked = 'https://example.com/slides/background.png';
const baseSlide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
const canvasSize = { width: 960, height: 540 };

const surfaces = [
	{
		name: 'presenter preview',
		render: (slide: PptxSlide) => (
			<ScaledSlidePreview slide={slide} canvasSize={canvasSize} templateElements={[]} />
		),
	},
	{
		name: 'Reading View',
		render: (slide: PptxSlide) => (
			<ReadingViewStage slide={slide} canvasSize={canvasSize} templateElements={[]} scale={1} />
		),
	},
];

for (const { name, render } of surfaces) {
	const markup = (slide: PptxSlide, allowed: boolean) =>
		renderToStaticMarkup(
			<LinkedContentScope allowed={allowed}>{render(slide)}</LinkedContentScope>,
		);

	describe(`${name} background image`, () => {
		it('reads once and paints the checked image on the consent-filtered slide', () => {
			const read = vi.fn(() => image);
			const slide = {
				...baseSlide,
				get backgroundImage() {
					return read();
				},
			};
			const html = markup(slide, true);

			expect(html).toContain('<img');
			expect(html).toContain(`src="${image}"`);
			expect(read).toHaveBeenCalledOnce();
		});

		it('omits a linked picture until existing linked-content consent permits it', () => {
			const slide = { ...baseSlide, backgroundImage: linked };

			expect(markup(slide, false)).not.toContain(linked);
			expect(markup(slide, true)).toContain(`src="${linked}"`);
		});

		it('does not render ordinary text as an image', () => {
			const slide = { ...baseSlide, backgroundImage: 'data:text/plain,notes' };

			expect(markup(slide, true)).not.toContain('<img');
		});
	});
}
