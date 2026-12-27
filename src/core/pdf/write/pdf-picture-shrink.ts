// What `optimizePdfPicture` does for `minimumSize`: loaded with the first picture to make smaller.
import { decodePngSamples, inflateSamples } from '../../drawingml/raster-decode';
import type { PdfOptimizeOptions } from './pdf-picture-resource';
import type { PdfImageResource } from './pdf-vector';

/** A smaller copy of `resource`, or `resource` itself when it needs none or none can be made. */
export async function shrinkPdfPicture(
	resource: PdfImageResource,
	drawnWidthPx: number,
	drawnHeightPx: number,
	options: PdfOptimizeOptions,
): Promise<{ resource: PdfImageResource; downsampled: boolean }> {
	const targetPpi = options.targetPpi ?? 150;
	const jpegQuality = options.jpegQuality ?? 0.78;
	const maxWidthPx =
		drawnWidthPx > 0 ? Math.max(1, Math.round((drawnWidthPx / 96) * targetPpi)) : resource.width;
	const maxHeightPx =
		drawnHeightPx > 0 ? Math.max(1, Math.round((drawnHeightPx / 96) * targetPpi)) : resource.height;
	const needsResize = resource.width > maxWidthPx || resource.height > maxHeightPx;
	if (!needsResize && resource.filter === 'DCTDecode') {
		return { resource, downsampled: false };
	}

	let decoded: { width: number; height: number; rgb: Uint8Array; alpha?: Uint8Array } | undefined;
	if (resource.filter === 'DCTDecode') {
		try {
			const { decodeInspectedJpeg } = await import('../../drawingml/jpeg-raster');
			decoded = await decodeInspectedJpeg(resource.data, {
				pixelWidth: resource.width,
				pixelHeight: resource.height,
			});
		} catch {
			return { resource, downsampled: false };
		}
	} else if (
		resource.filter === 'FlateDecode' &&
		resource.pngPredictor &&
		(resource.bitsPerComponent ?? 8) === 8 &&
		!resource.palette &&
		!resource.alpha &&
		needsResize
	) {
		const rgb = decodePngSamples(
			resource.data,
			resource.width,
			resource.height,
			resource.pngPredictor,
		);
		if (rgb) decoded = { width: resource.width, height: resource.height, rgb };
	} else if (
		resource.filter === 'FlateDecode' &&
		!resource.pngPredictor &&
		!resource.palette &&
		(resource.colorSpace ?? 'DeviceRGB') === 'DeviceRGB' &&
		needsResize
	) {
		// A browser-decoded picture: Flate-compressed 8-bit RGB, with an optional alpha plane.
		const pixels = resource.width * resource.height;
		const rgb = inflateSamples(resource.data, pixels * 3);
		const alpha = resource.alpha
			? resource.alpha.filter
				? inflateSamples(resource.alpha.data, pixels)
				: resource.alpha.data
			: undefined;
		if (rgb && (!resource.alpha || (alpha && alpha.length === pixels)))
			decoded = { width: resource.width, height: resource.height, rgb, ...(alpha && { alpha }) };
	} else if (!resource.filter && resource.data.length === resource.width * resource.height * 3) {
		decoded = {
			width: resource.width,
			height: resource.height,
			rgb: resource.data,
			...(resource.alpha && !resource.alpha.filter ? { alpha: resource.alpha.data } : {}),
		};
	}
	if (!decoded) return { resource, downsampled: false };

	const { encodeJpeg, hasTransparency, resampleRaster } =
		await import('../../drawingml/raster-resample');
	const { raster } = resampleRaster(decoded, maxWidthPx, maxHeightPx);
	const resized = raster.width < resource.width || raster.height < resource.height;
	if (hasTransparency(raster.alpha)) {
		if (!resized || raster.rgb.length + (raster.alpha?.length ?? 0) >= resource.data.length)
			return { resource, downsampled: false };
		return {
			resource: {
				width: raster.width,
				height: raster.height,
				data: raster.rgb,
				...(raster.alpha ? { alpha: { data: raster.alpha } } : {}),
			},
			downsampled: true,
		};
	}

	let jpeg: Uint8Array;
	try {
		jpeg = await (options.encodeJpeg ?? encodeJpeg)(
			raster.width,
			raster.height,
			raster.rgb,
			jpegQuality,
		);
	} catch {
		return { resource, downsampled: false };
	}
	// A flat drawing or an already small JPEG can grow, even with fewer pixels: keep the original.
	if (jpeg.byteLength >= resource.data.byteLength) {
		return { resource, downsampled: false };
	}
	return {
		resource: {
			width: raster.width,
			height: raster.height,
			data: jpeg,
			filter: 'DCTDecode',
		},
		downsampled: true,
	};
}
