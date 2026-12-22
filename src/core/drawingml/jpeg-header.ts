import { exifVerticalDpi } from './picture-exif-density';

/** Limits for the raster authoring commands, before handing bytes to a browser decoder. */
export const MAX_PICTURE_EDIT_BYTES = 24 * 1024 * 1024;
export const MAX_PICTURE_EDIT_PIXELS = 16_000_000;
export const MAX_PICTURE_EDIT_EDGE = 8192;

export interface PictureRasterHeader {
	type: 'image/png' | 'image/jpeg';
	width: number;
	height: number;
}

export function canEditRasterDimensions(width: number, height: number): boolean {
	return (
		Number.isInteger(width) &&
		Number.isInteger(height) &&
		width > 0 &&
		height > 0 &&
		width <= MAX_PICTURE_EDIT_EDGE &&
		height <= MAX_PICTURE_EDIT_EDGE &&
		width * height <= MAX_PICTURE_EDIT_PIXELS
	);
}

/** The size a JPEG frame header gives; `metadata` sees each APP0 and APP1 segment on the way. */
export function jpegHeader(
	bytes: DataView,
	metadata?: (marker: number, cursor: number, length: number) => void,
): PictureRasterHeader | undefined {
	let cursor = 2;
	let header: PictureRasterHeader | undefined;
	for (let count = 0; count < 4096 && cursor + 4 <= bytes.byteLength; count++) {
		if (bytes.getUint8(cursor++) !== 0xff) return undefined;
		while (cursor < bytes.byteLength && bytes.getUint8(cursor) === 0xff) cursor++;
		if (cursor + 3 > bytes.byteLength) return undefined;
		const marker = bytes.getUint8(cursor++);
		const length = bytes.getUint16(cursor);
		if (length < 2 || cursor + length > bytes.byteLength) return undefined;
		if (marker === 0xda) return header;
		if (marker === 0xe0 || marker === 0xe1) metadata?.(marker, cursor, length);
		if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xcc].includes(marker)) {
			if (header || ![0xc0, 0xc1, 0xc2].includes(marker) || length < 8) return undefined;
			const height = bytes.getUint16(cursor + 3);
			const width = bytes.getUint16(cursor + 5);
			if (!canEditRasterDimensions(width, height)) return undefined;
			header = { type: 'image/jpeg', width, height };
		}
		// Standalone markers and hierarchical/multiple-frame JPEG are outside this path.
		if (
			marker <= 0x01 ||
			(marker >= 0xd0 && marker <= 0xd9) ||
			marker === 0xde ||
			marker === 0xdf
		) {
			return undefined;
		}
		cursor += length;
	}
	return undefined;
}

/** Physical JPEG height from EXIF resolution, falling back to JFIF when it is unavailable. */
export function readJpegPhysicalHeightPt(input: Uint8Array): number | undefined {
	if (input.byteLength < 24 || input.byteLength > MAX_PICTURE_EDIT_BYTES) return undefined;
	const bytes = new DataView(input.buffer, input.byteOffset, input.byteLength);
	if (bytes.getUint16(0) !== 0xffd8) return undefined;
	let dpi: number | undefined;
	let exifDpi: number | undefined;
	const header = jpegHeader(bytes, (marker, cursor, length) => {
		const payload = cursor + 2;
		if (marker === 0xe1) {
			if (
				length >= 8 &&
				bytes.getUint32(payload) === 0x45786966 &&
				bytes.getUint16(payload + 4) === 0
			) {
				exifDpi ??= exifVerticalDpi(
					new DataView(input.buffer, input.byteOffset + payload + 6, length - 8),
				);
			}
			return;
		}
		if (
			dpi !== undefined ||
			length < 16 ||
			bytes.getUint32(payload) !== 0x4a464946 ||
			bytes.getUint8(payload + 4) !== 0
		) {
			return;
		}
		const unit = bytes.getUint8(payload + 7);
		const horizontal = bytes.getUint16(payload + 8);
		const vertical = bytes.getUint16(payload + 10);
		if (!horizontal || !vertical) return;
		if (unit === 0 && horizontal === vertical) dpi = 96;
		else if (unit === 1) dpi = vertical;
		else if (unit === 2) dpi = vertical * 2.54;
	});
	const resolution = exifDpi ?? dpi;
	return header && resolution ? (header.height * 72) / resolution : undefined;
}
