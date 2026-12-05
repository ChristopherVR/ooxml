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

const MAX_METAFILE_BYTES = 2 * 1024 * 1024;
const MAX_SVG_MARKUP = 4 * 1024 * 1024;
const PNG_IEND = [0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82];
const EMR_COMMENT = 70;
const EMR_EOF = 14;
const EMF_PLUS_COMMENT = 0x2b464d45;
const EMF_PLUS_DRAW_STRING = 0x401c;
const META_ESCAPE = 0x0626;
const MFCOMMENT = 0x000f;
const WMFC_COMMENT = 0x43464d57;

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
	if (bytes.byteLength < 18 || bytes.byteLength > MAX_METAFILE_BYTES) return false;
	const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (
		bytes.byteLength >= 88 &&
		header.getUint32(0, true) === 1 &&
		header.getUint32(40, true) === 0x464d4520
	)
		return header.getUint32(52, true) <= METAFILE_PICTURE_OPTIONS.maxRecords;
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
		// With font files, emf-converter (up to 5.0.8 at least) lays out an EMF+ text line made
		// only of spaces forever: that one record grows an array until the heap runs out, which
		// neither `timeoutMs` nor `maxRecords` can stop. Such a picture is replayed without them.
		const fonts = request.fonts?.length && !hasBlankEmfPlusTextLine(bytes) ? request.fonts : [];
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
			...(fonts.length ? { fonts: [...fonts] } : {}),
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

/**
 * Whether an EMF+ DrawString record of the metafile, or of the EMF a WMF carries in its
 * comments, has a line made only of spaces.
 */
export function hasBlankEmfPlusTextLine(bytes: Uint8Array): boolean {
	const emf = bytes.byteLength >= 8 && readUint32(bytes, 0) === 1 ? bytes : embeddedEmf(bytes);
	if (!emf) return false;
	for (let at = 0; at + 8 <= emf.byteLength;) {
		const type = readUint32(emf, at);
		const size = readUint32(emf, at + 4);
		if (size < 8 || at + size > emf.byteLength || type === EMR_EOF) break;
		if (type === EMR_COMMENT && size >= 16 && readUint32(emf, at + 12) === EMF_PLUS_COMMENT) {
			const end = Math.min(at + size, at + 12 + readUint32(emf, at + 8));
			for (let record = at + 16; record + 12 <= end;) {
				const recordSize = readUint32(emf, record + 4);
				if (recordSize < 12 || record + recordSize > end) break;
				if (readUint16(emf, record) === EMF_PLUS_DRAW_STRING && recordSize >= 40) {
					const length = Math.min(readUint32(emf, record + 20), Math.floor((recordSize - 40) / 2));
					if (hasBlankLine(emf, record + 40, length)) return true;
				}
				record += recordSize;
			}
		}
		at += size;
	}
	return false;
}

/** Whether the UTF-16LE text at `offset` has a line of spaces only (CR and LF end a line). */
function hasBlankLine(bytes: Uint8Array, offset: number, length: number): boolean {
	let spaces = false;
	let other = false;
	for (let index = 0; index < length; index++) {
		const code = readUint16(bytes, offset + index * 2);
		if (code === 10 || code === 13) {
			if (spaces && !other) return true;
			spaces = other = false;
		} else if (code === 32) spaces = true;
		else other = true;
	}
	return spaces && !other;
}

/** The EMF a WMF carries in its META_ESCAPE comment chunks, if any. */
function embeddedEmf(bytes: Uint8Array): Uint8Array | undefined {
	if (bytes.byteLength < 18) return undefined;
	const start = readUint32(bytes, 0) === 0x9ac6cdd7 ? 22 : 0;
	const chunks: Uint8Array[] = [];
	for (let at = start + readUint16(bytes, start + 2) * 2; at + 6 <= bytes.byteLength;) {
		const size = readUint32(bytes, at) * 2;
		const fn = readUint16(bytes, at + 4);
		if (size < 6 || at + size > bytes.byteLength || fn === 0) break;
		if (
			fn === META_ESCAPE &&
			size >= 44 &&
			readUint16(bytes, at + 6) === MFCOMMENT &&
			readUint32(bytes, at + 10) === WMFC_COMMENT
		) {
			const length = Math.min(readUint32(bytes, at + 32), size - 44);
			chunks.push(bytes.subarray(at + 44, at + 44 + length));
		}
		at += size;
	}
	if (!chunks.length) return undefined;
	const emf = new Uint8Array(chunks.reduce((total, chunk) => total + chunk.byteLength, 0));
	let offset = 0;
	for (const chunk of chunks) {
		emf.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return emf;
}

function readUint16(bytes: Uint8Array, offset: number): number {
	return (bytes[offset] ?? 0) | ((bytes[offset + 1] ?? 0) << 8);
}

function readUint32(bytes: Uint8Array, offset: number): number {
	return (readUint16(bytes, offset) | (readUint16(bytes, offset + 2) << 16)) >>> 0;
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
