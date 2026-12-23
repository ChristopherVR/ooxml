// The crop and mirroring of a picture (ODF 1.3 Part 3, 20.179 `fo:clip` and 20.345
// `style:mirror`). `fo:clip` gives how far in from each edge the picture is cut, as a length at the
// picture's own size, so both directions need the density the file states.
import { DEFAULT_PIXEL_DENSITY, rasterPixelDensity } from '../../drawingml/raster-density';
import type { DrawingPictureCrop } from '../../drawingml/picture-crop';
import type { ImageObject } from '../model';
import type { cellPictureInfo } from '../rich-values';
import { lengthToPoints } from './odf';

type PictureInfo = NonNullable<ReturnType<typeof cellPictureInfo>>;
export type PictureLook = Pick<ImageObject, 'crop' | 'flipH' | 'flipV'>;

/** `fo:clip` names the sides in this order. */
const SIDES = ['cropTop', 'cropRight', 'cropBottom', 'cropLeft'] as const;
/** A side can be cut, or pushed out, by this many times the picture. */
const MAX_CROP = 100;

/** The size in points along each side of `SIDES`. */
function sizes({ pixelWidth, pixelHeight }: PictureInfo, bytes: Uint8Array): number[] {
	const density = rasterPixelDensity(bytes) ?? DEFAULT_PIXEL_DENSITY;
	const w = (pixelWidth / density.x) * 72;
	const h = (pixelHeight / density.y) * 72;
	return [h, w, h, w];
}

/** Whether something of the picture is left. */
const leaves = ({ cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0 }: DrawingPictureCrop) =>
	cropLeft + cropRight < 1 && cropTop + cropBottom < 1;

/** The crop, undefined for none and null for one that cannot be read. */
function readClip(raw: string, size: readonly number[]): DrawingPictureCrop | undefined | null {
	if (raw === 'auto') return undefined;
	const parts = /^rect\(([^()]{1,200})\)$/
		.exec(raw)?.[1]!
		.trim()
		.split(/\s*,\s*|\s+/);
	if (parts?.length !== 4) return null;
	const crop: DrawingPictureCrop = {};
	for (const [i, side] of SIDES.entries()) {
		const cut = parts[i] === 'auto' ? 0 : lengthToPoints(parts[i]);
		if (cut === undefined) return null;
		// To the 100,000th that DrawingML can hold.
		const part = Math.round((cut / size[i]!) * 100_000) / 100_000;
		if (!(Math.abs(part) <= MAX_CROP)) return null;
		if (part) crop[side] = part;
	}
	if (!leaves(crop)) return null;
	return Object.keys(crop).length ? crop : undefined;
}

/** What a picture cannot show here, with the value that changes nothing. */
const PLAIN: readonly (readonly [string, RegExp])[] = [
	['stroke', /^none$/],
	['fill', /^none$/],
	['shadow', /^hidden$/],
	['color-mode', /^standard$/],
	['color-inversion', /^false$/],
	['luminance', /^0(?:\.0*)?%$/],
	['contrast', /^0(?:\.0*)?%$/],
	['red', /^0(?:\.0*)?%$/],
	['green', /^0(?:\.0*)?%$/],
	['blue', /^0(?:\.0*)?%$/],
	['gamma', /^(?:100(?:\.0*)?%|1(?:\.0*)?)$/],
	['image-opacity', /^100(?:\.0*)?%$/],
	['border', /^none$/],
];

/** The crop and mirroring of a graphic style; `lost` is called for anything else in it. */
export function readPictureLook(
	props: ReadonlyMap<string, string>,
	info: PictureInfo,
	bytes: Uint8Array,
	lost: () => void,
): PictureLook {
	const look: PictureLook = {};
	const clip = props.get('graphic:clip')?.trim();
	const crop = clip ? readClip(clip, sizes(info, bytes)) : undefined;
	if (crop) look.crop = crop;
	for (const word of props.get('graphic:mirror')?.trim().split(/\s+/) ?? [])
		if (word === 'horizontal') look.flipH = true;
		else if (word === 'vertical') look.flipV = true;
		// The others turn the picture on odd or even pages only.
		else if (word !== 'none') lost();
	const changed = PLAIN.some(([key, plain]) => {
		const value = props.get(`graphic:${key}`);
		return value !== undefined && !plain.test(value.trim());
	});
	if (crop === null || changed) lost();
	return look;
}

/** The graphic properties for the crop and mirroring, or undefined for a crop that leaves nothing. */
export function pictureLookXml(
	{ crop, flipH, flipV }: PictureLook,
	info: PictureInfo,
	bytes: Uint8Array,
): string | undefined {
	const mirror = [flipV && 'vertical', flipH && 'horizontal'].filter(Boolean).join(' ');
	const turned = mirror ? ` style:mirror="${mirror}"` : '';
	const cuts = SIDES.map((side) => crop?.[side] ?? 0);
	if (!cuts.some(Boolean)) return turned;
	if (!leaves(crop!) || !cuts.every((cut) => Math.abs(cut) <= MAX_CROP)) return undefined;
	const size = sizes(info, bytes);
	const lengths = cuts.map((cut, i) => `${Number((cut * size[i]!).toFixed(6))}pt`);
	return `${turned} fo:clip="rect(${lengths.join(', ')})"`;
}
