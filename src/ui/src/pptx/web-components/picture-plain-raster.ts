import { MAX_PICTURE_EDIT_BYTES, readPlainRasterHeader } from 'ooxml-core/pptx';

import { pictureDataUrl } from './picture-worker-client';

/** The pixel size of a GIF, BMP or WebP picture; `undefined` for another format. */
export async function plainRasterSize(
	source: Blob,
): Promise<{ width: number; height: number } | undefined> {
	const header = readPlainRasterHeader(await source.arrayBuffer());
	return header && { width: header.width, height: header.height };
}

/**
 * A chosen picture as Change Picture can use it. A PNG or JPEG is returned as it is, for the
 * picture worker to check. A GIF stays one (`data`), so it keeps moving, unless its pixels are
 * needed; every other picture becomes a PNG, which each version of Office shows.
 */
export async function usablePicture(
	file: Blob,
	needsPixels: boolean,
	signal: AbortSignal,
): Promise<{ png: Blob } | { data: string }> {
	if (file.size > MAX_PICTURE_EDIT_BYTES) throw new Error('Picture exceeds the byte limit');
	const header = readPlainRasterHeader(await file.arrayBuffer());
	if (!header) return { png: file };
	const source = file.slice(0, file.size, header.type);
	const bitmap = await createImageBitmap(source);
	try {
		signal.throwIfAborted();
		const fits =
			(bitmap.width === header.width && bitmap.height === header.height) ||
			// A WebP can say in its metadata that it is shown on its side.
			(header.type === 'image/webp' &&
				bitmap.width === header.height &&
				bitmap.height === header.width);
		if (!fits) throw new Error('Picture size does not match its header');
		if (header.type === 'image/gif' && !needsPixels) return { data: await pictureDataUrl(source) };
		const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
		const context = canvas.getContext('2d');
		if (!context) throw new Error('Cannot process picture');
		context.drawImage(bitmap, 0, 0);
		return { png: await canvas.convertToBlob({ type: 'image/png' }) };
	} finally {
		bitmap.close();
	}
}
