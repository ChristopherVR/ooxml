// The browser's own image decoder and encoder for Compress Pictures: far faster than the core's
// pure-JS codec, which stays the fallback where there is no canvas. The core still checks type,
// bytes and pixels before anything is handed here.
import type { compressPictureBytes } from 'ooxml-core/opc/compress-pictures';

export type PictureCodec = NonNullable<Parameters<typeof compressPictureBytes>[2]['codec']>;

const canvasOf = (width: number, height: number) => {
	const canvas = document.createElement('canvas');
	canvas.width = width;
	canvas.height = height;
	return canvas;
};

/** A codec over `createImageBitmap` and a 2D canvas, or undefined when this browser has none. */
export function canvasRasterCodec(): PictureCodec | undefined {
	if (typeof createImageBitmap !== 'function' || typeof document === 'undefined') return undefined;
	try {
		if (!canvasOf(1, 1).getContext('2d')) return undefined;
	} catch {
		return undefined;
	}
	return {
		async decode(bytes, mimeType) {
			// Orientation and colour profiles are the stored pixels' business, not the browser's.
			const bitmap = await createImageBitmap(new Blob([bytes.slice()], { type: mimeType }), {
				imageOrientation: 'none',
				colorSpaceConversion: 'none',
			});
			try {
				const context = canvasOf(bitmap.width, bitmap.height).getContext('2d')!;
				context.drawImage(bitmap, 0, 0);
				const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
				const pixels = bitmap.width * bitmap.height;
				const rgb = new Uint8Array(pixels * 3);
				const alpha = new Uint8Array(pixels);
				let transparent = false;
				for (let i = 0; i < pixels; i++) {
					rgb[i * 3] = data[i * 4]!;
					rgb[i * 3 + 1] = data[i * 4 + 1]!;
					rgb[i * 3 + 2] = data[i * 4 + 2]!;
					const a = data[i * 4 + 3]!;
					alpha[i] = a;
					if (a < 255) transparent = true;
				}
				return {
					width: bitmap.width,
					height: bitmap.height,
					rgb,
					...(transparent ? { alpha } : {}),
				};
			} finally {
				bitmap.close();
			}
		},
		async encode(raster, format, quality) {
			const canvas = canvasOf(raster.width, raster.height);
			const context = canvas.getContext('2d')!;
			const image = context.createImageData(raster.width, raster.height);
			for (let i = 0; i < raster.width * raster.height; i++) {
				image.data[i * 4] = raster.rgb[i * 3]!;
				image.data[i * 4 + 1] = raster.rgb[i * 3 + 1]!;
				image.data[i * 4 + 2] = raster.rgb[i * 3 + 2]!;
				image.data[i * 4 + 3] = raster.alpha ? raster.alpha[i]! : 255;
			}
			context.putImageData(image, 0, 0);
			const blob = await new Promise<Blob | null>((resolve) =>
				canvas.toBlob(resolve, format, quality),
			);
			// A browser that cannot write the format returns PNG; the core then uses its own encoder.
			if (!blob || blob.type !== format) return undefined;
			return new Uint8Array(await blob.arrayBuffer());
		},
	};
}
