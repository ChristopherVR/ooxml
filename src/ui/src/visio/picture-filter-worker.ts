/// <reference lib="webworker" />
import type { VisioImage } from 'ooxml-core/visio';
import { loadVisioPictureFilters } from 'ooxml-core/visio/ui';
import { visioWorkerScope } from './worker-scope';

export interface PictureFilterRequest {
	bytes: Uint8Array;
	mimeType: VisioImage['mimeType'];
	/** As the file header states them, checked before anything is decoded. */
	pixelWidth: number;
	pixelHeight: number;
	filter: Required<Pick<VisioImage, 'blur' | 'sharpen' | 'denoise'>>;
}
/** `null` when the picture cannot be filtered. */
export type PictureFilterResponse = Pick<
	VisioImage,
	'bytes' | 'mimeType' | 'pixelWidth' | 'pixelHeight'
> | null;

/** The picture with its filters, decoded and encoded by the browser. */
async function filtered(request: PictureFilterRequest): Promise<PictureFilterResponse> {
	const { decodePng, filterVisioPixels, jpegScansTooOften, VISIO_FILTER_PIXELS } =
		await loadVisioPictureFilters();
	const { mimeType, filter } = request;
	const bytes = Uint8Array.from(request.bytes);
	const jpeg = mimeType === 'image/jpeg';
	const { pixelWidth, pixelHeight } = request;
	if (jpeg && jpegScansTooOften(bytes, pixelWidth * pixelHeight)) return null;
	const bitmap = await createImageBitmap(new Blob([bytes], { type: mimeType }));
	const pixels = bitmap.width * bitmap.height;
	const scale = Math.min(1, Math.sqrt(VISIO_FILTER_PIXELS / pixels));
	const width = Math.max(1, Math.round(bitmap.width * scale));
	const height = Math.max(1, Math.round(bitmap.height * scale));
	const canvas = new OffscreenCanvas(width, height);
	const context = canvas.getContext('2d', { willReadFrequently: true })!;
	context.imageSmoothingQuality = 'high';
	context.drawImage(bitmap, 0, 0, width, height);
	bitmap.close();
	const data = context.getImageData(0, 0, width, height);
	// A canvas keeps no colour under a see-through pixel, but the filters mix it in.
	const exact =
		mimeType === 'image/png' && scale === 1 && data.data.some((v, i) => i % 4 === 3 && v < 255)
			? decodePng(bytes)
			: undefined;
	if (exact?.alpha)
		for (let i = 0; i < pixels; i++) {
			data.data.set(exact.rgb.subarray(i * 3, i * 3 + 3), i * 4);
			data.data[i * 4 + 3] = exact.alpha[i]!;
		}
	filterVisioPixels(data.data, width, height, filter);
	context.putImageData(data, 0, 0);
	const blob = await canvas.convertToBlob(
		jpeg ? { type: 'image/jpeg', quality: 0.95 } : { type: 'image/png' },
	);
	return {
		bytes: new Uint8Array(await blob.arrayBuffer()),
		mimeType: jpeg ? 'image/jpeg' : 'image/png',
		pixelWidth: width,
		pixelHeight: height,
	};
}

if (visioWorkerScope) {
	const worker = visioWorkerScope;
	worker.addEventListener('message', (event: MessageEvent<PictureFilterRequest>) => {
		void filtered(event.data).then(
			(result) => worker.postMessage(result, result ? [result.bytes.buffer] : []),
			() => worker.postMessage(null),
		);
	});
}
