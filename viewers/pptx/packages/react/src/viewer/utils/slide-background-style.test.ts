import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { getReactSlideBackgroundStyle } from './slide-background-style';

describe('getReactSlideBackgroundStyle', () => {
	it('adapts shared background properties to React camel-case keys', () => {
		const style = getReactSlideBackgroundStyle({
			id: 'slide-1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [],
			backgroundColor: '#123456',
			backgroundImage: 'data:image/png;base64,abc',
		});

		expect(style).toStrictEqual({
			forcedColorAdjust: 'none',
			backgroundColor: '#123456',
			backgroundImage: undefined,
			backgroundSize: '100% 100%',
			backgroundRepeat: 'no-repeat',
			// The resolved background, published for shapes that use the slide background fill.
			'--pptx-slide-bg-color': '#123456',
			'--pptx-slide-bg-image': 'url("data:image/png;base64,abc")',
			'--pptx-slide-bg-repeat': 'no-repeat',
			'--pptx-slide-bg-x': '0px',
			'--pptx-slide-bg-y': '0px',
		});
	});

	it('passes signed slide image offsets to background-filled shapes', () => {
		const style = getReactSlideBackgroundStyle(
			{
				id: 'slide-1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				backgroundImage: 'data:image/png;base64,abc',
				backgroundImageProperties: {
					fillRectLeft: 0.25,
					fillRectRight: -0.25,
					fillRectTop: -0.2,
					fillRectBottom: 0.2,
				},
			},
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style).toMatchObject({
			'--pptx-slide-bg-x': '240px',
			'--pptx-slide-bg-y': '-108px',
			backgroundImage: undefined,
			backgroundSize: '100% 100%',
		});
	});

	it('paints a crop with a moved destination on the stage', () => {
		const style = getReactSlideBackgroundStyle(
			{
				elements: [],
				backgroundImage: 'data:image/png;base64,abc',
				backgroundImageProperties: { cropLeft: 0.5, fillRectLeft: 0.5 },
			},
			{ widthPx: 960, heightPx: 540 },
		);
		expect(style.backgroundImage).toContain('linear-gradient(to right, #ffffff 50%');
		expect(style.backgroundImage).toContain('url("data:image/png;base64,abc")');
		expect(style.backgroundPosition).toBe('0% 0%');
	});

	it('anchors a shadeToTitle gradient on the title placeholder when a slide size is supplied', () => {
		const style = getReactSlideBackgroundStyle(
			{
				id: 'slide-1',
				rId: 'rId1',
				slideNumber: 1,
				backgroundGradient: 'linear-gradient(90.00deg, #000000 0%, #ffffff 100%)',
				backgroundShadeToTitle: true,
				elements: [
					{
						id: 'title1',
						type: 'text',
						x: 0,
						y: 0,
						width: 100,
						height: 50,
						placeholderType: 'title',
					} as unknown as PptxElement,
				],
			},
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style.backgroundImage).not.toBe('linear-gradient(90.00deg, #000000 0%, #ffffff 100%)');
		expect(style.backgroundImage).toMatch(/^url\("data:image\/svg\+xml,/u);
	});
});
