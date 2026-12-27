import { inspectBmp, inspectDecodableBmp } from '../drawingml/bmp-inspection';
import {
	checkedImageLimits,
	inspectRasterImageStructure,
	RasterImageError,
	type ImageLimits,
	type RasterImageInfo,
} from '../drawingml/raster-image';
import { inspectSvgPicture } from '../drawingml/static-svg-picture';
import { hasTiffSignature, inspectTiff } from '../drawingml/tiff-picture';
import { inspectVisioEmfAdmission } from './emf-admission';
import { emfInputView } from './emf-admission-input';
import { emfFrameInches, emfFrameSize } from './metafile-played';

import {
	VISIO_EMF_CONVERSION_LIMITS,
	VISIO_EMF_CONVERSION_MAX_DIMENSION,
} from './emf-admission-types';

export type VisioPictureMime =
	| RasterImageInfo['mimeType']
	| 'image/bmp'
	| 'image/tiff'
	| 'image/svg+xml'
	| 'image/x-emf';
export type VisioPictureInfo = Omit<RasterImageInfo, 'mimeType'> & {
	mimeType: VisioPictureMime;
	/** Not for a browser's own decoder: inserting it stores the decoded picture as a PNG. */
	decode?: true;
	/** The size a metafile was made for; other pictures are inserted by their pixels. */
	inches?: { width: number; height: number };
};

/** The check a browser-ready file passes, else `decodable`'s for one this library decodes itself. */
function admitted<T>(strict: () => T, decodable: () => T): { value: T; decode?: true } {
	try {
		return { value: strict() };
	} catch (error) {
		if (!(error instanceof RasterImageError) || error.code !== 'unsupported-image') throw error;
		return { value: decodable(), decode: true };
	}
}

/**
 * Inspect picture bytes. `decode` marks a BMP or a TIFF with several images: `picture-decode.ts`
 * turns it into a plain picture (a TIFF's first image) before it is drawn or stored.
 */
export function inspectPicture(bytes: Uint8Array, limits: ImageLimits, allowEmf: boolean) {
	const view = emfInputView(bytes);
	if (!view) throw new RasterImageError('invalid-image', 'Expected fixed, unshared picture bytes.');
	const data = new Uint8Array(view.buffer, view.byteOffset, view.byteLength);
	if (data[0] === 0x42 && data[1] === 0x4d) {
		const {
			value: [pixelWidth, pixelHeight],
			decode,
		} = admitted(
			() => inspectBmp(view, limits),
			() => inspectDecodableBmp(view, limits),
		);
		return { mimeType: 'image/bmp' as const, pixelWidth, pixelHeight, ...(decode && { decode }) };
	}
	if (hasTiffSignature(view)) {
		const { value: tiff, decode } = admitted(
			() => inspectTiff(view, limits),
			() => inspectTiff(view, limits, { firstImageOnly: true }),
		);
		return {
			mimeType: 'image/tiff' as const,
			pixelWidth: tiff.pixelWidth,
			pixelHeight: tiff.pixelHeight,
			tiff,
			...(decode && { decode }),
		};
	}
	if (allowEmf && view.byteLength >= 4 && view.getUint32(0, true) === 1) {
		const result = inspectVisioEmfAdmission(data, VISIO_EMF_CONVERSION_LIMITS);
		const { header } = result;
		if (result.status !== 'admitted' || !header) {
			const code =
				result.status === 'unsupported'
					? 'unsupported-image'
					: result.status === 'budget-exceeded'
						? 'image-limit'
						: 'invalid-image';
			throw new RasterImageError(code, result.diagnostics[0]?.message ?? 'Invalid EMF picture.');
		}
		// The picture is its frame, with the margin around what is drawn.
		const frame = emfFrameSize(data);
		const pixelWidth = frame ? Math.max(1, Math.round(frame.width)) : header.pixelWidth;
		const pixelHeight = frame ? Math.max(1, Math.round(frame.height)) : header.pixelHeight;
		if (Math.max(pixelWidth, pixelHeight) > VISIO_EMF_CONVERSION_MAX_DIMENSION)
			throw new RasterImageError('image-limit', 'EMF dimensions exceed 2048 pixels.');
		const inches = emfFrameInches(data);
		return {
			mimeType: 'image/x-emf' as const,
			pixelWidth,
			pixelHeight,
			...(inches && { inches }),
		};
	}
	const prefix = new TextDecoder().decode(data.subarray(0, 64)).trimStart();
	if (prefix.startsWith('<')) {
		const { pixelWidth, pixelHeight, root } = inspectSvgPicture(data, limits);
		return { mimeType: 'image/svg+xml' as const, pixelWidth, pixelHeight, svg: root };
	}
	return inspectRasterImageStructure(data, limits);
}

export function inspectPictureInput(bytes: Uint8Array) {
	return inspectPicture(bytes, checkedImageLimits(bytes, {}), true);
}
