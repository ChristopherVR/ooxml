/**
 * table-style-image.ts - resolve a table cell's image fill (`a:tcPr/a:blipFill`)
 * to CSS.
 *
 * A table cell filled with an image parsed to no fill at all before this
 * module existed: `applyCellFillStyle` (core) had no `a:blipFill` branch, so
 * `PptxTableCellStyle.fillMode` never became `'image'`. Now that the core
 * parser resolves the blip relationship to a path (see
 * `backgroundImageFillPath` / `backgroundImageFillData` on
 * {@link PptxTableCellStyle}), this is the one place that path becomes CSS,
 * consumed by {@link cellStyleToCss} (and, through it, `tableCellCss`) so all
 * five bindings render it identically.
 *
 * Table parsing is synchronous, so the archive-relative path is resolved
 * lazily by the viewer's load pipeline (mirroring picture elements parsed
 * with `eagerDecodeImages: false`): `backgroundImageFillPath` starts out as a
 * raw archive path, which is not a usable CSS `url()`, and is patched to
 * `backgroundImageFillData` (a `data:`/`blob:` URL) once resolved. An
 * already-external `http(s):`/`data:` target is usable immediately from
 * either field.
 */
import { cssPictureUrl } from 'ooxml-core/opc';
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import { getCachedNativeImageSize, probeNativeImageSize } from './image-native-size';
import { getPictureTileCss, statesPictureDensity } from './image-tiling';
import { isSafeImageSrc } from './resource-src';

/** Resolved CSS for a table cell's image fill. */
export interface CellImageFillCss {
	backgroundImage: string;
	backgroundSize: string;
	backgroundPosition: string;
	backgroundRepeat: string;
}

/** Whether a cell's picture address can be shown as it is, with no further resolution needed. */
export const isDisplayableImageUrl = (url: string): boolean => isSafeImageSrc(url);

/** `a:tile`: the picture repeats at its own size times the tile's scale. */
function tiledCellCss(
	tile: NonNullable<PptxTableCellStyle['backgroundImageFillTile']>,
	style: PptxTableCellStyle,
	backgroundImage: string,
): CellImageFillCss {
	const url = style.backgroundImageFillData ?? style.backgroundImageFillPath ?? '';
	const native = getCachedNativeImageSize(url);
	const { tileScaleX = 1, tileScaleY = 1 } = tile;
	const unscaled = tileScaleX === 1 && tileScaleY === 1;
	// A scaled or mirrored tile needs the picture's size, for the next drawing.
	if (
		!native &&
		(!unscaled || (tile.tileFlip && tile.tileFlip !== 'none') || statesPictureDensity(url))
	) {
		void probeNativeImageSize(url);
	}
	const css = getPictureTileCss(native ? tile : { ...tile, tileFlip: 'none' }, url, native);
	return {
		backgroundImage: String(css.backgroundImage ?? backgroundImage),
		backgroundSize: !native && unscaled ? 'auto' : String(css.backgroundSize),
		backgroundPosition: String(css.backgroundPosition ?? '0% 0%'),
		backgroundRepeat: 'repeat',
	};
}

/**
 * Resolve a cell's image fill to CSS background properties.
 *
 * Returns `null` when the style is not an image fill, or when the only
 * available reference is a raw archive path the load pipeline has not
 * resolved to a displayable URL yet (the cell then falls back to whatever
 * lower-priority background the caller applies, exactly like an unresolved
 * picture element shows no image until its path resolves).
 */
export function cellImageFillCss(style: PptxTableCellStyle): CellImageFillCss | null {
	if (style.fillMode !== 'image') {
		return null;
	}
	const backgroundImage = cssPictureUrl(
		style.backgroundImageFillData ?? style.backgroundImageFillPath,
	);
	if (!backgroundImage) {
		return null;
	}
	const css = style.backgroundImageFillTile
		? tiledCellCss(style.backgroundImageFillTile, style, backgroundImage)
		: {
				backgroundImage,
				// `a:stretch` over the whole cell, which is what the writers save and the SVG export draws.
				backgroundSize: '100% 100%',
				backgroundPosition: 'center',
				backgroundRepeat: 'no-repeat',
			};
	const opacity = style.backgroundImageFillOpacity;
	// A tile without its pixel size has no size of its own to keep through the fade.
	if (opacity !== undefined && opacity < 1 && css.backgroundSize !== 'auto') {
		css.backgroundImage = fadedImage(css.backgroundImage, opacity);
	}
	return css;
}

const CLEAR_PIXEL =
	'url("data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7")';

/** `image` at `opacity`. Firefox has no cross-fade, and draws it opaque. */
function fadedImage(image: string, opacity: number): string {
	const faded = `-webkit-cross-fade(${CLEAR_PIXEL}, ${image}, ${Math.round(opacity * 100)}%)`;
	const probes = typeof globalThis.CSS?.supports === 'function';
	return !image.startsWith('url(') || (probes && !CSS.supports('background-image', faded))
		? image
		: faded;
}
