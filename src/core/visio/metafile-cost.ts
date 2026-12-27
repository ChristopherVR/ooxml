import {
	inspectRasterImageStructure,
	RASTER_IMAGE_LIMITS,
	RasterImageError,
} from '../drawingml/raster-image';

/**
 * The most coordinate data one drawing call of a metafile may hold. The converter looks at its
 * deadline between records only, and the time a figure takes grows with the square of its points:
 * about a second for this many, and minutes for a record of a few hundred kilobytes.
 */
export const METAFILE_FIGURE_BYTES = 16 * 1024;

/** Records with pixels or program data, whose size says nothing about the points they draw. */
const EMF_BITMAPS = new Set([70, 76, 77, 78, 79, 80, 81, 93, 94, 114, 116]);
const WMF_BITMAPS = new Set([
	0x0142, 0x01f9, 0x0626, 0x0922, 0x0940, 0x0b23, 0x0b41, 0x0d33, 0x0f43,
]);
const EMF_COMMENT = 70;
const EMF_BEGIN_PATH = 59;
const EMF_END_PATH = 60;
const PLUS_SIGNATURE = 0x2b464d45;
const PLUS_OBJECT = 0x4008;

/** Whether a picture file inside a metafile has more pixels than a picture on the page may have. */
export function isHugePicture(bytes: Uint8Array): boolean {
	try {
		inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS, { allowPngMetadataErrors: true });
	} catch (error) {
		// Any other fault is the converter's to find.
		return error instanceof RasterImageError && error.code === 'image-limit';
	}
	return false;
}

/** Whether the EMF+ records of one comment keep to the limit. */
function plusIsCheap(view: DataView, start: number, end: number): boolean {
	for (let at = start; at + 12 <= end;) {
		const size = view.getUint32(at + 4, true);
		if (size < 12 || size > end - at) return true;
		const flags = view.getUint16(at + 2, true);
		const kind = (flags >>> 8) & 0x7f;
		if (view.getUint16(at, true) === PLUS_OBJECT && (kind === 1 || kind === 5)) {
			const image = at + 12 + (flags & 0x8000 ? 4 : 0);
			if (
				kind === 5 &&
				image + 28 <= at + size &&
				view.getUint32(image, true) >>> 12 === 0xdbc01 &&
				// A metafile, whose own records are not looked at here, or a picture file.
				(view.getUint32(image + 4, true) === 2 ||
					isHugePicture(
						new Uint8Array(view.buffer, view.byteOffset + image + 28, at + size - image - 28),
					))
			)
				return false;
		} else if (size > METAFILE_FIGURE_BYTES || flags & 0x8000) return false;
		at += size;
	}
	return true;
}

/**
 * Whether every figure of an EMF or WMF is small enough for the converter's deadline to hold.
 * Records it cannot follow are left to the converter, which stops at them too.
 */
export function isCheapMetafile(bytes: Uint8Array): boolean {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (bytes.length >= 88 && view.getUint32(0, true) === 1) {
		let path: number | undefined;
		for (let at = 0; at + 8 <= bytes.length;) {
			const type = view.getUint32(at, true);
			const size = view.getUint32(at + 4, true);
			if (size < 8 || size > bytes.length - at) return true;
			if (type === EMF_BEGIN_PATH) path = 0;
			else if (type === EMF_END_PATH) path = undefined;
			if (type === EMF_COMMENT) {
				if (size >= 16 && view.getUint32(at + 12, true) === PLUS_SIGNATURE) {
					const end = Math.min(at + size, at + 12 + view.getUint32(at + 8, true));
					if (!plusIsCheap(view, at + 16, end)) return false;
				}
			} else if (!EMF_BITMAPS.has(type)) {
				// The records between BeginPath and EndPath make one figure.
				if (path !== undefined) path += size;
				if (Math.max(size, path ?? 0) > METAFILE_FIGURE_BYTES) return false;
			}
			at += size;
		}
		return true;
	}
	let at = view.getUint32(0, true) === 0x9ac6cdd7 ? 40 : 18;
	while (at + 6 <= bytes.length) {
		const size = view.getUint32(at, true) * 2;
		if (size < 6 || size > bytes.length - at) return true;
		if (size > METAFILE_FIGURE_BYTES && !WMF_BITMAPS.has(view.getUint16(at + 4, true)))
			return false;
		at += size;
	}
	return true;
}
