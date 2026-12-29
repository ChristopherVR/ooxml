import { createImageElement, naturalSizeAtDensity, pictureUrlDensity } from 'ooxml-core/pptx';
import type { ImagePptxElement } from 'ooxml-core/pptx';

import type { CanvasSize } from '../types';

const isPositiveFinite = (value: number): boolean => Number.isFinite(value) && value > 0;
const MAX_SVG_FALLBACK_PX = 1600;

/**
 * Rasterize a loaded SVG `HTMLImageElement` onto an offscreen `<canvas>` so older
 * Office readers that do not understand `asvg:svgBlip` see a real PNG instead of
 * a 1×1 transparent placeholder. Returns `undefined` when canvas rendering is
 * unavailable (for example, in non-canvas test environments).
 */
function rasterizeSvgFallback(
	image: HTMLImageElement,
	naturalWidth: number,
	naturalHeight: number,
): string | undefined {
	if (typeof document === 'undefined') return undefined;
	try {
		const scale = Math.min(1, MAX_SVG_FALLBACK_PX / Math.max(naturalWidth, naturalHeight));
		const width = Math.max(1, Math.round(naturalWidth * scale));
		const height = Math.max(1, Math.round(naturalHeight * scale));
		const canvas = document.createElement('canvas');
		canvas.width = width;
		canvas.height = height;
		const ctx = canvas.getContext('2d');
		if (!ctx) return undefined;
		ctx.drawImage(image, 0, 0, width, height);
		const png = canvas.toDataURL('image/png');
		return png.startsWith('data:image/png;base64,') ? png : undefined;
	} catch {
		return undefined;
	}
}

/**
 * Decode a local image File/Blob into a centred element at the size PowerPoint
 * inserts it: the pixels at the resolution the file states, shrunk to fit the
 * slide. Dimensions are slide pixels; image bytes are preserved.
 *
 * Resolves null for unsupported/unreadable images, invalid bounds, cancellation,
 * or unavailable browser APIs. Importing this module is safe outside a browser.
 * No slide, selection, history, clipboard, or network state is changed. The
 * caller must still validate its document/slide destination before committing.
 */
export function createImageElementFromFile(
	file: Blob,
	canvasSize: CanvasSize,
	signal?: AbortSignal,
): Promise<ImagePptxElement | null> {
	const { width: canvasWidth, height: canvasHeight } = canvasSize;
	if (
		!file.type.startsWith('image/') ||
		file.size === 0 ||
		!isPositiveFinite(canvasWidth) ||
		!isPositiveFinite(canvasHeight) ||
		signal?.aborted ||
		typeof FileReader === 'undefined' ||
		typeof Image === 'undefined'
	) {
		return Promise.resolve(null);
	}

	return new Promise((resolve) => {
		let reader: FileReader | undefined;
		let image: HTMLImageElement | undefined;
		let settled = false;

		const finish = (element: ImagePptxElement | null): void => {
			if (settled) {
				return;
			}
			settled = true;
			signal?.removeEventListener('abort', abort);
			if (reader) {
				reader.onload = reader.onerror = reader.onabort = null;
				if (reader.readyState === 1) {
					reader.abort();
				}
			}
			if (image) {
				image.onload = image.onerror = null;
				image.removeAttribute('src');
			}
			resolve(element);
		};
		const abort = (): void => finish(null);

		try {
			reader = new FileReader();
			reader.onerror = reader.onabort = abort;
			reader.onload = () => {
				const dataUrl = reader?.result;
				if (typeof dataUrl !== 'string' || !dataUrl.startsWith('data:image/')) {
					finish(null);
					return;
				}
				try {
					image = new Image();
					image.onerror = abort;
					image.onload = () => {
						const pixels = { width: image!.naturalWidth, height: image!.naturalHeight };
						if (!isPositiveFinite(pixels.width) || !isPositiveFinite(pixels.height)) {
							finish(null);
							return;
						}
						const { width: naturalWidth, height: naturalHeight } = naturalSizeAtDensity(
							pixels,
							pictureUrlDensity(dataUrl),
						);
						const scale = Math.min(1, canvasWidth / naturalWidth, canvasHeight / naturalHeight);
						const width = naturalWidth * scale;
						const height = naturalHeight * scale;
						if (!isPositiveFinite(width) || !isPositiveFinite(height)) {
							finish(null);
							return;
						}
						const svgFallback = /^data:image\/svg\+xml\b/i.test(dataUrl)
							? rasterizeSvgFallback(image!, pixels.width, pixels.height)
							: undefined;
						finish(
							createImageElement(dataUrl, {
								x: (canvasWidth - width) / 2,
								y: (canvasHeight - height) / 2,
								width,
								height,
								...(svgFallback ? { svgFallback } : {}),
							}),
						);
					};
					image.src = dataUrl;
				} catch {
					finish(null);
				}
			};
			signal?.addEventListener('abort', abort, { once: true });
			reader.readAsDataURL(file);
		} catch {
			finish(null);
		}
	});
}
