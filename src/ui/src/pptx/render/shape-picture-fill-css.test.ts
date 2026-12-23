import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { clearNativeImageSizeCache } from '../../image-native-size';
import { getComputedFillStyle } from './fill-style';
import { shapePictureFillCss } from './shape-picture-fill-css';

const URL = 'data:image/png;base64,AAAA';

afterEach(() => clearNativeImageSizeCache());

describe('shape picture fill css', () => {
	it('stretches over the whole box by default', () => {
		expect(shapePictureFillCss({}, URL)).toStrictEqual({
			backgroundColor: 'transparent',
			backgroundImage: `url("${URL}")`,
			backgroundRepeat: 'no-repeat',
			backgroundSize: '100% 100%',
		});
	});

	it('insets a stretched picture by its signed offsets, in px with the box size', () => {
		const css = shapePictureFillCss(
			{
				fillImageMode: 'stretch',
				fillImageLayout: { fillRectLeft: 0.1, fillRectRight: 0.3, fillRectTop: -0.5 },
			},
			URL,
			{ width: 200, height: 100 },
		);
		expect(css.backgroundSize).toBe('60% 150%');
		expect(css.backgroundPosition).toBe('20px -50px');
		expect(
			shapePictureFillCss({ fillImageLayout: { fillRectLeft: 0.25, fillRectRight: 0.25 } }, URL)
				.backgroundPosition,
		).toBe('50% 0%');
	});

	it('shows nothing of a picture squeezed to no size', () => {
		expect(
			shapePictureFillCss({ fillImageLayout: { fillRectLeft: 0.6, fillRectRight: 0.6 } }, URL)
				.backgroundImage,
		).toBe('none');
	});

	it('tiles at the picture size, anchored and offset like a tiled picture', () => {
		expect(shapePictureFillCss({ fillImageMode: 'tile' }, URL)).toMatchObject({
			backgroundRepeat: 'repeat',
			backgroundSize: 'auto',
			backgroundPosition: '0% 0%',
		});
		const css = shapePictureFillCss(
			{
				fillImageMode: 'tile',
				fillImageLayout: { tileAlignment: 'ctr', tileOffsetX: 6, tileScaleX: 0.5, tileScaleY: 0.5 },
			},
			URL,
		);
		expect(css.backgroundPosition).toBe('calc(50% + 6px) 50%');
		expect(css.backgroundSize).toBe('50% 50%');
	});

	it('mirrors alternate tiles', () => {
		const css = shapePictureFillCss(
			{ fillImageMode: 'tile', fillImageLayout: { tileFlip: 'xy' } },
			URL,
		);
		expect(css.backgroundImage.startsWith('url("data:image/svg+xml,')).toBe(true);
	});

	it('is what the canvas paints for a shape picture fill', () => {
		const element = {
			id: 's',
			type: 'shape',
			x: 0,
			y: 0,
			width: 100,
			height: 50,
			shapeStyle: {
				fillMode: 'image',
				fillImageUrl: URL,
				fillImageMode: 'stretch',
				fillImageLayout: { fillRectTop: 0.2 },
			},
		} as PptxElement;
		expect(getComputedFillStyle(element)).toMatchObject({
			backgroundSize: '100% 80%',
			backgroundPosition: '0px 10px',
		});
	});
});
