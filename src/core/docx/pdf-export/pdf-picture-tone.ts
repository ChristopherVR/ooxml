import type { DrawingPictureEffect } from '../../drawingml/picture-effects';
import type { PdfImageResource } from '../../pdf/write/pdf-vector';

/** A grayscale conversion or a black-and-white threshold on the 8-bit luminance scale. */
type Tone = 'gray' | number;

export function pictureTone(
	effects: readonly DrawingPictureEffect[] | undefined,
): Tone | undefined {
	let tone: Tone | undefined;
	for (const effect of effects ?? []) {
		if (effect.kind === 'grayscale') tone ??= 'gray';
		if (effect.kind === 'standard' && effect.name === 'biLevel') {
			const threshold = effect.values?.threshold;
			if (threshold !== undefined) tone = threshold * 255;
		}
	}
	return tone;
}

function applyTone(rgb: Uint8Array, tone: Tone): Uint8Array {
	const data = new Uint8Array(rgb.length);
	for (let sample = 0; sample < rgb.length; sample += 3) {
		// Word thresholds the full 16.16 luminance, including when grayscl precedes biLevel.
		const luminance =
			(13927 * rgb[sample]! + 46885 * rgb[sample + 1]! + 4725 * rgb[sample + 2]!) / 65536;
		const sampleTone = tone === 'gray' ? Math.floor(luminance) : luminance >= tone ? 255 : 0;
		data.fill(sampleTone, sample, sample + 3);
	}
	return data;
}

/** Apply the effects to colour samples while keeping the original alpha plane. */
export async function monochromePdfPicture(
	resource: PdfImageResource,
	tone: Tone,
	decode: () => Promise<PdfImageResource | null>,
): Promise<PdfImageResource | undefined> {
	if (resource.palette) return { ...resource, palette: applyTone(resource.palette, tone) };
	if (resource.colorSpace === 'DeviceGray' && tone === 'gray') return resource;
	let rgb = resource.data;
	if (resource.filter === 'DCTDecode') {
		const { decodeInspectedJpeg } = await import('../../drawingml/jpeg-raster');
		try {
			rgb = (
				await decodeInspectedJpeg(resource.data, {
					pixelWidth: resource.width,
					pixelHeight: resource.height,
				})
			).rgb;
		} catch {
			return undefined;
		}
	} else if (resource.pngPredictor) {
		const decoded = await decode();
		if (decoded?.width !== resource.width || decoded.height !== resource.height || decoded.filter)
			return undefined;
		rgb = decoded.data;
	} else if (resource.filter) return undefined;
	if (rgb.length !== resource.width * resource.height * 3) return undefined;
	return {
		width: resource.width,
		height: resource.height,
		data: applyTone(rgb, tone),
		...(resource.alpha ? { alpha: resource.alpha } : {}),
		...(resource.interpolate ? { interpolate: true } : {}),
	};
}
