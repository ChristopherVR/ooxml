import {
	canEditRasterDimensions,
	jpegHeader,
	MAX_PICTURE_EDIT_BYTES,
	type PictureRasterHeader,
} from './jpeg-header';

// The JPEG reader is a file of its own, so the Word loader does not load the PNG one with it.
export {
	canEditRasterDimensions,
	MAX_PICTURE_EDIT_BYTES,
	MAX_PICTURE_EDIT_EDGE,
	MAX_PICTURE_EDIT_PIXELS,
	readJpegPhysicalHeightPt,
	type PictureRasterHeader,
} from './jpeg-header';

function pngHeader(bytes: DataView): PictureRasterHeader | undefined {
	const width = bytes.getUint32(16);
	const height = bytes.getUint32(20);
	if (
		bytes.getUint32(8) !== 13 ||
		bytes.getUint32(12) !== 0x49484452 ||
		!canEditRasterDimensions(width, height)
	)
		return undefined;
	// Exclude animated PNGs and malformed chunk boundaries before native decoding.
	let cursor = 33;
	for (let count = 0; count < 50_000 && cursor + 12 <= bytes.byteLength; count++) {
		const length = bytes.getUint32(cursor);
		const type = bytes.getUint32(cursor + 4);
		cursor += length + 12;
		if (cursor > bytes.byteLength || type === 0x6163544c || type === 0x49484452) return undefined;
		if (type === 0x49454e44) {
			return length === 0 && cursor === bytes.byteLength
				? { type: 'image/png', width, height }
				: undefined;
		}
	}
	return undefined;
}

export function readPictureRasterHeader(buffer: ArrayBuffer): PictureRasterHeader | undefined {
	if (buffer.byteLength < 24 || buffer.byteLength > MAX_PICTURE_EDIT_BYTES) return undefined;
	const bytes = new DataView(buffer);
	if (bytes.getUint32(0) === 0x89504e47 && bytes.getUint32(4) === 0x0d0a1a0a)
		return pngHeader(bytes);
	return bytes.getUint16(0) === 0xffd8 ? jpegHeader(bytes) : undefined;
}
