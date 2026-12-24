// The crop and mirroring of a saved picture; `picture-look.ts` reads them back.
import {
	MAX_CROP,
	SIDES,
	leaves,
	sideSizes,
	type PictureInfo,
	type PictureLook,
} from './picture-look';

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
	const size = sideSizes(info, bytes);
	const lengths = cuts.map((cut, i) => `${Number((cut * size[i]!).toFixed(6))}pt`);
	return `${turned} fo:clip="rect(${lengths.join(', ')})"`;
}
