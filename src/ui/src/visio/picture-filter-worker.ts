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
export type PictureFilterResponse =
	| (Pick<VisioImage, 'bytes' | 'mimeType' | 'pixelWidth' | 'pixelHeight'> & {
			/** A photo with less of its colour detail, for a file without room for `bytes`. */
			smaller?: Uint8Array;
	  })
	| null;

/** The colour type stands at a fixed place, in the header that comes first. */
const pngWithPalette = ({ mimeType, bytes }: PictureFilterRequest) =>
	mimeType === 'image/png' && bytes[25] === 3;

/** The picture with its filters, decoded and encoded by the browser. */
export async function filterPicture(request: PictureFilterRequest): Promise<PictureFilterResponse> {
	const { decodePng, filterVisioPixels, jpegScansTooOften, VISIO_FILTER_PIXELS } =
		await loadVisioPictureFilters();
	const { mimeType } = request;
	let { filter } = request;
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
	const seeThrough = data.data.some((value, i) => i % 4 === 3 && value < 255);
	// Visio hardly changes an opaque picture with a palette when it denoises it, by a rule that is not
	// known: leaving it as it is comes much nearer than the median.
	if (filter.denoise && !seeThrough && (mimeType === 'image/gif' || pngWithPalette(request))) {
		if (!filter.blur && !filter.sharpen) return null;
		filter = { ...filter, denoise: 0 };
	}
	// A canvas keeps no colour under a see-through pixel, but the filters mix it in.
	const exact =
		mimeType === 'image/png' && scale === 1 && seeThrough ? decodePng(bytes) : undefined;
	if (exact?.alpha)
		for (let i = 0; i < pixels; i++) {
			data.data.set(exact.rgb.subarray(i * 3, i * 3 + 3), i * 4);
			data.data[i * 4 + 3] = exact.alpha[i]!;
		}
	filterVisioPixels(data.data, width, height, filter);
	context.putImageData(data, 0, 0);
	const encoded = async (type: 'image/jpeg' | 'image/png', quality?: number) => {
		const blob = await canvas.convertToBlob({ type, ...(quality && { quality }) });
		return new Uint8Array(await blob.arrayBuffer());
	};
	const size = { pixelWidth: width, pixelHeight: height };
	if (!jpeg) return { bytes: await encoded('image/png'), mimeType: 'image/png', ...size };
	// Below the best quality browsers halve the colours of a JPEG, which sharpening makes plain to see.
	return {
		bytes: await encoded('image/jpeg', 1),
		smaller: await encoded('image/jpeg', 0.95),
		mimeType: 'image/jpeg',
		...size,
	};
}

if (visioWorkerScope) {
	const worker = visioWorkerScope;
	worker.addEventListener('message', (event: MessageEvent<PictureFilterRequest>) => {
		void filterPicture(event.data).then(
			(result) =>
				worker.postMessage(
					result,
					result ? [result.bytes, result.smaller].flatMap((part) => part?.buffer ?? []) : [],
				),
			() => worker.postMessage(null),
		);
	});
}
