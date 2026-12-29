/**
 * The CSS background a shape's picture or texture fill paints with
 * (`ShapeStyle.fillMode === 'image'`), honouring its layout
 * (`ShapeStyle.fillImageLayout`): a tiled fill (`a:tile`) repeats the picture
 * with the tile's offset, scale, alignment and mirror, as tiled pictures do
 * (`image-tiling.ts`); a stretched fill (`a:stretch/a:fillRect`) stretches it
 * into the box inset by its signed offsets.
 *
 * A tile's scale is a share of the picture's own size, so the first paint
 * starts decoding the picture to learn it and later paints use it; until then
 * the scale falls back to a share of the box.
 *
 * @module render/shape-picture-fill-css
 */
import { cssPictureUrl } from 'ooxml-core/opc';
import type { ShapeStyle } from 'ooxml-core/pptx';

import { getCachedNativeImageSize, probeNativeImageSize } from '../../image-native-size';
import { getPictureTileCss, statesPictureDensity } from './image-tiling';

/** The background properties of a picture fill. */
export interface ShapePictureFillCss {
	backgroundColor: string;
	backgroundImage: string;
	backgroundRepeat: string;
	backgroundSize: string;
	backgroundPosition?: string;
}

const finite = (value: number | undefined): number =>
	typeof value === 'number' && Number.isFinite(value) ? value : 0;

/**
 * The background of picture `url` filling `style`'s shape, a box of `width` x
 * `height` px (when known, the stretch offsets are placed in px).
 */
export function shapePictureFillCss(
	style: Pick<ShapeStyle, 'fillImageMode' | 'fillImageLayout'>,
	url: string,
	box: { width?: number | undefined; height?: number | undefined } = {},
): ShapePictureFillCss {
	const layout = style.fillImageLayout ?? {};
	const image = cssPictureUrl(url) ?? 'none';
	if (style.fillImageMode === 'tile') {
		const scaled = layout.tileScaleX !== undefined || layout.tileScaleY !== undefined;
		const nativeSize = getCachedNativeImageSize(url);
		if (!nativeSize && (scaled || statesPictureDensity(url))) {
			void probeNativeImageSize(url);
		}
		const tile = getPictureTileCss(layout, url, nativeSize, true);
		const css: ShapePictureFillCss = {
			backgroundColor: 'transparent',
			backgroundImage: String(tile['backgroundImage'] ?? image),
			backgroundRepeat: 'repeat',
			backgroundSize: String(tile['backgroundSize'] ?? 'auto'),
		};
		if (tile['backgroundPosition'] !== undefined) {
			css.backgroundPosition = String(tile['backgroundPosition']);
		}
		return css;
	}
	const l = finite(layout.fillRectLeft);
	const t = finite(layout.fillRectTop);
	const r = finite(layout.fillRectRight);
	const b = finite(layout.fillRectBottom);
	const css: ShapePictureFillCss = {
		backgroundColor: 'transparent',
		backgroundImage: image,
		backgroundRepeat: 'no-repeat',
		backgroundSize: '100% 100%',
	};
	if (l === 0 && t === 0 && r === 0 && b === 0) {
		return css;
	}
	const sizeW = 1 - l - r;
	const sizeH = 1 - t - b;
	if (sizeW <= 0 || sizeH <= 0) {
		// The picture is squeezed to nothing: nothing of it shows.
		return { ...css, backgroundImage: 'none' };
	}
	css.backgroundSize = `${round(sizeW * 100)}% ${round(sizeH * 100)}%`;
	css.backgroundPosition = `${axisPosition(l, sizeW, box.width)} ${axisPosition(t, sizeH, box.height)}`;
	return css;
}

const round = (value: number): number => Math.round(value * 1000) / 1000;

/**
 * One axis of the stretched picture's origin, `inset` of the box from its
 * start: in px when the box size is known, else as the CSS percentage that
 * puts it there (`p%` aligns the same point of picture and box).
 */
function axisPosition(inset: number, size: number, boxPx: number | undefined): string {
	if (typeof boxPx === 'number' && Number.isFinite(boxPx) && boxPx > 0) {
		return `${round(inset * boxPx)}px`;
	}
	return Math.abs(1 - size) > 1e-6 ? `${round((inset / (1 - size)) * 100)}%` : '0%';
}
