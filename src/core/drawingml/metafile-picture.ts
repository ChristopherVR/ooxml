/**
 * EMF and WMF pictures for the headless PDF exports: a bounded replay through `emf-converter`,
 * as vectors when the caller can draw the converter's SVG, otherwise as pixels.
 */

/** Limits of one metafile replay. */
export const METAFILE_PICTURE_OPTIONS = {
	dpiScale: 1,
	maxWidth: 2048,
	maxHeight: 2048,
	maxCanvasDimension: 2048,
	maxRecords: 12_000,
	timeoutMs: 3000,
};

// A scanned page can carry several MiB in one DIB record. Bound the input separately
// from the replay's record count, canvas size and deadline.
const MAX_EMF_BYTES = 16 * 1024 * 1024;
const MAX_WMF_BYTES = 2 * 1024 * 1024;
const MAX_SVG_MARKUP = 4 * 1024 * 1024;
const PNG_IEND = [0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82];

/** A metafile replayed into pixels: 8-bit RGBA, `width * height * 4` bytes. */
export interface MetafileRaster {
	width: number;
	height: number;
	rgba: Uint8Array | Uint8ClampedArray;
}

export interface MetafilePictureRequest<T> {
	/** The drawn size, in CSS pixels: the raster replay is bounded by it. */
	width: number;
	height: number;
	/** Font files the raster replay may draw text with. */
	fonts?: readonly Uint8Array[];
	/** Prefix of the ids in the converter's SVG, so several drawings can share a document. */
	idPrefix: string;
	/**
	 * Prepares the converter's SVG for drawing, or returns undefined to fall back to pixels.
	 * Called with `pathClips: false` first; when the pixel replay gives nothing either, it is
	 * called again with `pathClips: true`, so a drawing clipped by paths is not lost.
	 */
	vector?: (markup: string, options: { pathClips: boolean }) => Promise<T | undefined>;
}

/** Whether `bytes` start like an EMF, a WMF or a placeable WMF within the replay's size limit. */
export function isMetafilePicture(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 18 || bytes.byteLength > MAX_EMF_BYTES) return false;
	const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (
		bytes.byteLength >= 88 &&
		header.getUint32(0, true) === 1 &&
		header.getUint32(40, true) === 0x464d4520
	)
		return header.getUint32(52, true) <= METAFILE_PICTURE_OPTIONS.maxRecords;
	if (bytes.byteLength > MAX_WMF_BYTES) return false;
	const offset = header.getUint32(0, true) === 0x9ac6cdd7 ? 22 : 0;
	if (bytes.length < offset + 18) return false;
	const type = header.getUint16(offset, true);
	const version = header.getUint16(offset + 4, true);
	const length = header.getUint32(offset + 6, true) * 2;
	return (
		(type === 1 || type === 2) &&
		header.getUint16(offset + 2, true) === 9 &&
		(version === 0x0100 || version === 0x0300) &&
		length >= 18 &&
		length <= bytes.length - offset
	);
}

/**
 * Replays an EMF or WMF picture: as the caller's prepared vectors when `vector` accepts the
 * converter's SVG, otherwise as pixels at the drawn size. Undefined for input that is not a
 * metafile, is over budget, or that the converter cannot read.
 */
export async function convertMetafilePicture<T>(
	bytes: Uint8Array,
	request: MetafilePictureRequest<T>,
): Promise<{ vector: T } | { raster: MetafileRaster } | undefined> {
	if (!isMetafilePicture(bytes)) return undefined;
	try {
		const { convertMetafileToSvg, convertMetafileToImageData, getMetafileInfo } =
			await import('emf-converter');
		let markup: string | false | null | undefined;
		if (request.vector) {
			const info = await getMetafileInfo(bytes, {
				maxRecords: METAFILE_PICTURE_OPTIONS.maxRecords,
			});
			const records = info?.recordTypes;
			// These operations read the pixels already painted by earlier records.
			const needsReadback =
				records?.EMR_EXTFLOODFILL ||
				records?.META_FLOODFILL ||
				records?.META_EXTFLOODFILL ||
				records?.EMR_INVERTRGN ||
				records?.META_INVERTREGION;
			markup =
				!needsReadback &&
				(await convertMetafileToSvg(bytes, {
					...METAFILE_PICTURE_OPTIONS,
					// The converter includes its first SVG backend load in the replay deadline.
					timeoutMs: 5000,
					includeSize: true,
					exactRasterOps: false,
					idPrefix: request.idPrefix,
				}));
			if (markup && markup.length > MAX_SVG_MARKUP) markup = undefined;
			if (markup) {
				const vector = await request.vector(markup, { pathClips: false });
				if (vector !== undefined) return { vector };
			}
		}
		// The converter can paint things like hatch brushes that a PDF SVG writer cannot.
		// Device-coordinate bounds can be much larger than the printed picture. Replaying at
		// the picture's display size bounds per-record raster work.
		const raster = await convertMetafileToImageData(bytes, {
			...METAFILE_PICTURE_OPTIONS,
			maxWidth: Math.min(METAFILE_PICTURE_OPTIONS.maxWidth, Math.max(1, Math.ceil(request.width))),
			maxHeight: Math.min(
				METAFILE_PICTURE_OPTIONS.maxHeight,
				Math.max(1, Math.ceil(request.height)),
			),
			...(request.fonts?.length ? { fonts: [...request.fonts] } : {}),
		});
		if (raster)
			return { raster: { width: raster.width, height: raster.height, rgba: raster.data } };
		// Clip paths are approximated as vectors, which still beats a missing picture.
		const vector = markup && request.vector && (await request.vector(markup, { pathClips: true }));
		if (vector) return { vector };
	} catch {
		// Invalid, unsupported or over-budget input.
	}
	return undefined;
}

/** GDI+ can pad PNG data in EMF records to four bytes after IEND. */
export function stripEmfPngPadding(bytes: Uint8Array, mime: string): Uint8Array {
	if (mime !== 'image/png' || bytes.length % 4 !== 0) return bytes;
	let end = bytes.length;
	while (end > bytes.length - 3 && bytes[end - 1] === 0) end--;
	return end < bytes.length &&
		PNG_IEND.every((byte, index) => bytes[end - PNG_IEND.length + index] === byte)
		? bytes.subarray(0, end)
		: bytes;
}
