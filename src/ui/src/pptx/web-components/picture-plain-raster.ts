import { MAX_PICTURE_EDIT_BYTES, readPlainRasterHeader } from 'ooxml-core/pptx';

import { rasterizeSvg } from '../../picture-svg';
import { ownFormatPicture } from './picture-own-format';
import { pictureDataUrl } from './picture-worker-client';

/** The pixel size of a GIF, BMP or WebP picture; `undefined` for another format. */
export async function plainRasterSize(
	source: Blob,
): Promise<{ width: number; height: number } | undefined> {
	const header = readPlainRasterHeader(await source.arrayBuffer());
	return header && { width: header.width, height: header.height };
}

/** The size of an SVG picture in pixels, as the browser shows it. */
export async function svgPictureSize(source: Blob): Promise<{ width: number; height: number }> {
	const { width, height } = await rasterizeSvg(new Uint8Array(await source.arrayBuffer()));
	return { width, height };
}

/** Whether a chosen file is marked as SVG or starts as XML does; decoding it tells the rest. */
async function looksLikeSvg(file: Blob): Promise<boolean> {
	if (file.type === 'image/svg+xml') return true;
	return /^\s*</u.test(new TextDecoder().decode(await file.slice(0, 1024).arrayBuffer()));
}

/** Thrown for a picture that moves, by {@link stillPicture}. */
export class AnimatedPictureError extends Error {}

/** A picture of the slide for a command that works on its pixels and would stop a moving one. */
export async function stillPicture(source: Blob, signal: AbortSignal): Promise<Blob> {
	if (readPlainRasterHeader(await source.arrayBuffer())?.animated) throw new AnimatedPictureError();
	const usable = await usablePicture(source, true, signal);
	if (!('png' in usable)) throw new Error('Cannot process picture');
	return usable.png;
}

/**
 * A chosen picture as Change Picture can use it. A PNG or JPEG is returned as it is, for the
 * picture worker to check. A GIF stays one (`data`), so it keeps moving, unless its pixels are
 * needed. An SVG comes with a PNG of it (`svg` is its data URL), and an EMF, WMF or TIFF with a
 * drawing of it (`source` is the file, which the package keeps, as PowerPoint does). Every other
 * picture becomes a PNG, which each version of Office shows.
 */
export async function usablePicture(
	file: Blob,
	needsPixels: boolean,
	signal: AbortSignal,
): Promise<{ png: Blob; svg?: string; source?: string; vector?: boolean } | { data: string }> {
	if (file.size > MAX_PICTURE_EDIT_BYTES) throw new Error('Picture exceeds the byte limit');
	const header = readPlainRasterHeader(await file.arrayBuffer());
	if (!header) {
		const own = await ownFormatPicture(file, signal);
		if (own) return own;
		if (!(await looksLikeSvg(file))) return { png: file };
		const { png } = await rasterizeSvg(new Uint8Array(await file.arrayBuffer()));
		signal.throwIfAborted();
		return {
			png: new Blob([png.slice()], { type: 'image/png' }),
			svg: await pictureDataUrl(file.slice(0, file.size, 'image/svg+xml')),
		};
	}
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
