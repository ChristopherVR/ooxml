// Bake a picture's colour effects into a new PNG, for a picture every renderer must paint
// recoloured without carrying the effects itself (a background picture, see
// `PptxHandlerRuntimeBakedBackgroundPicture`). Loaded on demand: only such a picture needs a
// decoder.
import { decodeInspectedJpeg } from '../../../drawingml/jpeg-raster';
import { decodeLegacyRaster } from '../../../drawingml/legacy-raster';
import { decodeInspectedPng, type DecodedRaster } from '../../../drawingml/raster-decode';
import { encodePng } from '../../../drawingml/raster-encode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../../drawingml/raster-image';
import type { PptxImageEffects } from '../types';
import { applyBakedEffects, resolveBakedEffectSpec } from './baked-picture-effects';

async function decodeRaster(bytes: Uint8Array): Promise<DecodedRaster | undefined> {
	if (bytes.byteLength > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
	try {
		const info = inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS, {
			allowPngMetadataErrors: true,
		});
		if (info.mimeType === 'image/png') return decodeInspectedPng(bytes, info);
		if (info.mimeType === 'image/jpeg') return await decodeInspectedJpeg(bytes, info);
	} catch {
		// Malformed, over the raster limits, or a format the inspection does not know.
	}
	// An animated GIF gives its first frame: a recoloured one stands still.
	return decodeLegacyRaster(bytes);
}

/**
 * The PNG bytes of a PNG, JPEG, GIF, BMP or TIFF picture with the colour effects of `effects` applied to its
 * pixels (`a:alphaModFix` is not a colour effect and stays with the caller), or `undefined` when
 * the picture cannot be decoded or an effect cannot be baked.
 */
export async function bakePictureColorEffects(
	bytes: Uint8Array,
	effects: PptxImageEffects,
): Promise<Uint8Array | undefined> {
	let spec;
	try {
		spec = resolveBakedEffectSpec(effects);
	} catch {
		return undefined;
	}
	if (!spec) return undefined;
	const raster = await decodeRaster(bytes);
	if (!raster) return undefined;
	const { width, height } = raster;
	const baked = applyBakedEffects(
		{ width, height, data: raster.rgb, ...(raster.alpha && { alpha: { data: raster.alpha } }) },
		spec,
	);
	let rgb = baked.data;
	if (baked.colorSpace === 'DeviceGray') {
		rgb = new Uint8Array(width * height * 3);
		for (let pixel = 0; pixel < width * height; pixel++) {
			const gray = baked.data[pixel]!;
			rgb[pixel * 3] = gray;
			rgb[pixel * 3 + 1] = gray;
			rgb[pixel * 3 + 2] = gray;
		}
	}
	return encodePng(width, height, rgb, baked.alpha?.data);
}
