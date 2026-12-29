import { isTiledPicture, pictureTileAlignment } from 'ooxml-core/geometry';
/**
 * `a:blipFill/a:tile`: a picture painted as a repeating TEXTURE rather than one
 * stretched copy.
 *
 * ECMA-376 §20.1.8.58 gives the tile four independent knobs, all of which core
 * parses onto the element (`PptxHandlerRuntimePictureParsing` /
 * `PptxHandlerRuntimeShapeImageFill`):
 *
 *  - `@sx` / `@sy` - per-tile scale as a percentage of the source size.
 *  - `@tx` / `@ty` - the tile origin's offset (EMU; core converts to px).
 *  - `@algn`       - which point of the fill rectangle the tile grid is
 *                    anchored to (9 `ST_RectAlignment` values).
 *  - `@flip`       - mirror alternate tiles (`x` / `y` / `xy`).
 *
 * Only React rendered any of it; the other four bindings sent every picture
 * through `getImageFitStyle` and therefore drew a tiled texture (wood grain, a
 * hatch photo, a logo watermark) as ONE stretched copy. The logic is pure CSS
 * arithmetic with no framework in it, so it lives here and each binding only has
 * to pick the tiled branch in its picture template.
 *
 * @module render/image-tiling
 */
import { cssDrawingUrl, cssPictureUrl } from 'ooxml-core/opc';
import type { PptxElement, PptxImageLayout } from 'ooxml-core/pptx';
import { isImageLikeElement, naturalSizeAtDensity, pictureUrlDensity } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';
import type { NativeImageSize } from './image-native-size';
import { escapeSvgAttr } from './visual-effects';

/**
 * Whether this element paints its bitmap as a repeating tile (`isTiledPicture`).
 */
export function isImageTiled(element: PptxElement): boolean {
	return isImageLikeElement(element) && isTiledPicture(element);
}

/**
 * `a:tile/@algn` as the percentage pair CSS anchors a background at.
 *
 * A percentage `background-position` aligns the same percentage point of the
 * TILE with that percentage point of the box, which is exactly the OOXML
 * anchoring rule, and unlike the `left`/`center` keywords it composes with the
 * `@tx`/`@ty` offset inside a `calc()`.
 */
function tileAlignmentPercentages(alignment: string | undefined): { x: number; y: number } {
	const point = pictureTileAlignment(alignment);
	return { x: point.x * 100, y: point.y * 100 };
}

/** One axis of the tile origin: the alignment anchor plus the `@tx`/`@ty` offset. */
function tileAxisPosition(percent: number, offsetPx: number): string {
	if (offsetPx === 0) {
		return `${percent}%`;
	}
	if (percent === 0) {
		return `${offsetPx}px`;
	}
	// `calc()` is what lets the anchor and the offset coexist: the 4-value
	// `background-position` syntax cannot offset from a `center` anchor at all.
	return `calc(${percent}% + ${offsetPx}px)`;
}

/**
 * Bake `a:tile/@flip` into a single composite tile.
 *
 * CSS `background-repeat` cannot mirror alternate tiles, so the mirror is baked
 * into the tile itself: an inline SVG lays out 2 (`x` / `y`) or 4 (`xy`)
 * mirrored copies of the source, and that composite then repeats seamlessly -
 * each neighbour is the mirror of the last, exactly as PowerPoint tiles it.
 *
 * The source must be an embeddable `data:` URI: an SVG loaded as a `data:`
 * background has an opaque origin and cannot reference `blob:`/`http:` hrefs, so
 * for those sources this returns `undefined` and the caller keeps plain
 * (non-mirrored) repetition.
 *
 * @param src        - The tile image source (must start with `data:`).
 * @param flip       - Tile flip mode (`x` / `y` / `xy`).
 * @param scaleX     - Per-tile horizontal size as a percentage (e.g. 100 = 100%).
 * @param scaleY     - Per-tile vertical size as a percentage.
 * @param nativeSize - The source's native pixel size, when known (see
 *                     `image-native-size.ts`). When supplied, the doubled
 *                     tile is sized in absolute pixels (native size x scale)
 *                     per ECMA-376 §20.1.8.58, instead of a percentage of the
 *                     CONTAINER, which is the wrong reference frame.
 * @returns The composite `backgroundImage` + doubled `backgroundSize`, or
 *          `undefined` when no mirror applies / the source is not embeddable.
 */
export function buildMirrorTiledBackground(
	src: string,
	flip: 'x' | 'y' | 'xy',
	scaleX: number,
	scaleY: number,
	nativeSize?: NativeImageSize,
): { backgroundImage: string; backgroundSize: string } | undefined {
	if (!src.startsWith('data:')) {
		return undefined;
	}
	const flipX = flip === 'x' || flip === 'xy';
	const flipY = flip === 'y' || flip === 'xy';
	const cols = flipX ? 2 : 1;
	const rows = flipY ? 2 : 1;

	// `src` is a data URI straight off the element. An un-encoded SVG payload
	// (`data:image/svg+xml,<svg …>`) carries `<`, `&` and `"`, which would close
	// the href attribute and leave the tile SVG malformed.
	const href = escapeSvgAttr(src);
	const images: string[] = [];
	for (let cy = 0; cy < rows; cy++) {
		for (let cx = 0; cx < cols; cx++) {
			const mirrorX = flipX && cx % 2 === 1;
			const mirrorY = flipY && cy % 2 === 1;
			const sx = mirrorX ? -1 : 1;
			const sy = mirrorY ? -1 : 1;
			// After scale(-1) the unit cell spans [-1,0]; shift it back by +1 so it
			// lands in [0,1], then translate to the target grid cell (cx, cy).
			const tx = cx + (mirrorX ? 1 : 0);
			const ty = cy + (mirrorY ? 1 : 0);
			images.push(
				`<image href="${href}" x="0" y="0" width="1" height="1" ` +
					`preserveAspectRatio="none" transform="translate(${tx},${ty}) scale(${sx},${sy})"/>`,
			);
		}
	}

	const svg =
		`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${cols} ${rows}" ` +
		`width="${cols}" height="${rows}">${images.join('')}</svg>`;

	const backgroundSize = nativeSize
		? `${(nativeSize.width * scaleX * cols) / 100}px ${(nativeSize.height * scaleY * rows) / 100}px`
		: `${scaleX * cols}% ${scaleY * rows}%`;

	return {
		backgroundImage: cssDrawingUrl(svg),
		backgroundSize,
	};
}

/**
 * The CSS that paints a tiled picture, or `undefined` when the element is not
 * tiled.
 *
 * Returned as a full-size background layer, because a repeating fill cannot be
 * expressed on an `<img>`: the binding renders a `<div>` carrying this style in
 * place of the `<img>` it would otherwise emit.
 *
 * @param element    - The tiled picture element.
 * @param nativeSize - The picture's native (unscaled) pixel size, from
 *                     `image-native-size.ts`'s runtime probe, when a binding
 *                     has one available. Per ECMA-376 §20.1.8.58, `@sx`/`@sy`
 *                     are a percentage of the picture's OWN native size, not
 *                     of the box painting it, so passing this in switches the
 *                     tile to an absolute-pixel `backgroundSize` in the
 *                     correct reference frame. Omitted (or not yet resolved),
 *                     this falls back to today's container-relative
 *                     percentage so nothing regresses for a caller that
 *                     cannot supply it yet.
 */
export function getImageTilingStyle(
	element: PptxElement,
	nativeSize?: NativeImageSize,
): CssStyleMap | undefined {
	if (!isImageLikeElement(element) || !isImageTiled(element)) {
		return undefined;
	}
	return {
		...getPictureTileCss(element, element.svgData || element.imageData, nativeSize),
		width: '100%',
		height: '100%',
	};
}

/** Whether the picture at `url` states a resolution of its own, which its tiles repeat at. */
export function statesPictureDensity(url: string | undefined): boolean {
	const { x, y } = pictureUrlDensity(url);
	return differs(x) || differs(y);
}

/** Files at "96 dpi" state 3780 pixels per metre, which shows no difference on screen. */
const differs = (density: number) => Math.abs(density - 96) > 0.05;

/** The tile placement fields of a picture or of a shape's picture fill. */
export type PictureTileFields = Pick<
	PptxImageLayout,
	'tileOffsetX' | 'tileOffsetY' | 'tileScaleX' | 'tileScaleY' | 'tileFlip' | 'tileAlignment'
>;

/**
 * The background CSS of a picture `src` tiled by `tile` (the `a:tile`
 * fields), shared by tiled pictures and tiled picture fills of shapes. Without
 * the native size the scale falls back to a share of the box; `unscaledAuto`
 * keeps the picture's own size (`auto`) for a tile with no scale at all, as a
 * shape's picture fill always painted.
 */
export function getPictureTileCss(
	tile: PictureTileFields,
	src: string | undefined,
	nativeSize?: NativeImageSize,
	unscaledAuto = false,
): CssStyleMap {
	// `@sx`/`@sy` default to 100% when the attribute is absent.
	const scaleX = typeof tile.tileScaleX === 'number' ? tile.tileScaleX * 100 : 100;
	const scaleY = typeof tile.tileScaleY === 'number' ? tile.tileScaleY * 100 : 100;
	const offsetX = typeof tile.tileOffsetX === 'number' ? tile.tileOffsetX : 0;
	const offsetY = typeof tile.tileOffsetY === 'number' ? tile.tileOffsetY : 0;

	// `@algn` anchors the tile grid and `@tx`/`@ty` shift it from that anchor:
	// they COMPOSE. React let a non-zero offset replace the anchor entirely, so a
	// centre-anchored tile with a nudge was re-anchored to the top left.
	const anchor = tileAlignmentPercentages(tile.tileAlignment);
	const backgroundPosition = `${tileAxisPosition(anchor.x, offsetX)} ${tileAxisPosition(
		anchor.y,
		offsetY,
	)}`;

	const flip = tile.tileFlip;
	// A tile is a share of the picture at the resolution its file states, as PowerPoint sizes it.
	const density = pictureUrlDensity(src);
	const natural = nativeSize && naturalSizeAtDensity(nativeSize, density);
	const mirror =
		src && flip && flip !== 'none'
			? buildMirrorTiledBackground(src, flip, scaleX, scaleY, natural)
			: undefined;
	// Until the pixels are counted, an evenly scaled picture can still repeat at its true size.
	const address = cssPictureUrl(src);
	const resampled =
		!natural && address && density.x === density.y && scaleX === scaleY && differs(density.x)
			? `image-set(${address} ${Math.round((density.x / 96 / (scaleX / 100)) * 1e6) / 1e6}x)`
			: undefined;
	const backgroundSize = natural
		? `${(natural.width * scaleX) / 100}px ${(natural.height * scaleY) / 100}px`
		: resampled || (unscaledAuto && tile.tileScaleX === undefined && tile.tileScaleY === undefined)
			? 'auto'
			: `${scaleX}% ${scaleY}%`;

	const style: CssStyleMap = {
		backgroundRepeat: 'repeat',
		backgroundSize: mirror ? mirror.backgroundSize : backgroundSize,
		backgroundPosition,
	};
	const backgroundImage = mirror ? mirror.backgroundImage : (resampled ?? address);
	if (backgroundImage) {
		style.backgroundImage = backgroundImage;
	}
	return style;
}
