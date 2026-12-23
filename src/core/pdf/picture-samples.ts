// The samples of a PDF picture as plain bytes, for the exports that recolour a picture before they
// store it. DOM-free. Outside `write/`, whose files every bundle takes from the published entry: the
// bundles that only write PDFs do not need this one.
import { applyBakedEffects, type BakedEffectSpec } from '../drawingml/picture-bake';
import type { PdfImageResource } from './write/pdf-vector';

/** Unfiltered 8-bit samples (RGB or grey) with an unfiltered alpha plane, or undefined. */
export async function rawPictureSamples(
	resource: PdfImageResource,
): Promise<PdfImageResource | undefined> {
	let raw = resource;
	if (resource.filter === 'DCTDecode') {
		if (resource.colorSpace === 'DeviceCMYK') return undefined;
		try {
			const { decodeInspectedJpeg } = await import('../drawingml/jpeg-raster');
			const { rgb, width, height } = await decodeInspectedJpeg(resource.data, {
				pixelWidth: resource.width,
				pixelHeight: resource.height,
			});
			raw = { width, height, data: rgb };
		} catch {
			return undefined;
		}
	}
	const pixels = raw.width * raw.height;
	const channels = raw.data.length / pixels;
	if (
		raw.filter ||
		raw.palette ||
		(raw.bitsPerComponent ?? 8) !== 8 ||
		raw.alpha?.filter ||
		(channels !== 3 && channels !== 1) ||
		(raw.alpha && raw.alpha.data.length !== pixels)
	)
		return undefined;
	if (channels === 3) return raw;
	const rgb = new Uint8Array(pixels * 3);
	for (let index = 0; index < pixels; index++)
		rgb[index * 3] = rgb[index * 3 + 1] = rgb[index * 3 + 2] = raw.data[index]!;
	return {
		width: raw.width,
		height: raw.height,
		data: rgb,
		...(raw.alpha && { alpha: raw.alpha }),
	};
}

/** Colour effects baked into plain samples (RGB, or grey for grey scale results). */
export function bakePictureSamples(raw: PdfImageResource, spec: BakedEffectSpec): PdfImageResource {
	const { colorSpace, ...baked } = applyBakedEffects(
		{
			width: raw.width,
			height: raw.height,
			data: raw.data,
			...(raw.alpha ? { alpha: { data: raw.alpha.data } } : {}),
		},
		spec,
	);
	return { ...baked, ...(colorSpace === 'DeviceGray' ? { colorSpace } : {}) };
}
