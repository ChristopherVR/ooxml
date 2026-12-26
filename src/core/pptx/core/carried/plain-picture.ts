/**
 * A picture without what its file says besides the picture: title, author, document, camera, place.
 *
 * Only for the kinds whose structure is known here; of any other kind nothing is said.
 *
 * @module core/carried/plain-picture
 */
import { bytesNamePath, namesPath } from './private-traces';

/** Chunks of a PNG, besides the critical ones, that decide how it looks. */
const PNG_LOOK: ReadonlySet<string> = new Set(
	'tRNS gAMA cHRM sRGB iCCP cICP sBIT bKGD pHYs acTL fcTL fdAT'.split(' '),
);
const PNG_SIGNATURE = 8;

const join = (pieces: readonly Uint8Array[]): Uint8Array<ArrayBuffer> => {
	const result = new Uint8Array(pieces.reduce((length, piece) => length + piece.length, 0));
	let at = 0;
	for (const piece of pieces) {
		result.set(piece, at);
		at += piece.length;
	}
	return result;
};

const viewOf = ({ buffer, byteOffset, byteLength }: Uint8Array): DataView =>
	new DataView(buffer, byteOffset, byteLength);

function plainPng(bytes: Uint8Array): Uint8Array | undefined {
	const view = viewOf(bytes);
	if (bytes.length < PNG_SIGNATURE || view.getUint32(0) !== 0x89504e47) return undefined;
	const pieces = [bytes.subarray(0, PNG_SIGNATURE)];
	for (let at = PNG_SIGNATURE; at + 12 <= bytes.length;) {
		const end = at + 12 + view.getUint32(at);
		if (end > bytes.length) return undefined;
		const type = String.fromCharCode(...bytes.subarray(at + 4, at + 8));
		if (/^[A-Z]/u.test(type) || PNG_LOOK.has(type)) pieces.push(bytes.subarray(at, end));
		// What follows the end of the picture is not part of it.
		if (type === 'IEND') return join(pieces);
		at = end;
	}
	return undefined;
}

/** The orientation that the Exif data of a photo states, when it is not the usual one. */
function orientationOf(exif: Uint8Array): number | undefined {
	const view = viewOf(exif);
	const start = 10;
	if (exif.length < start + 8 || view.getUint32(4) !== 0x45786966) return undefined;
	const little = view.getUint16(start) === 0x4949;
	const table = start + view.getUint32(start + 4, little);
	if (table + 2 > exif.length) return undefined;
	const count = view.getUint16(table, little);
	for (let index = 0; index < count; index += 1) {
		const entry = table + 2 + index * 12;
		if (entry + 12 > exif.length) return undefined;
		if (view.getUint16(entry, little) !== 0x0112) continue;
		const value = view.getUint16(entry + 8, little);
		return value > 1 && value <= 8 ? value : undefined;
	}
	return undefined;
}

/** Exif data that states an orientation and nothing else. */
const orientationSegment = (orientation: number): Uint8Array =>
	Uint8Array.of(
		...[0xff, 0xe1, 0, 34, 0x45, 0x78, 0x69, 0x66, 0, 0],
		...[0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1],
		...[0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0],
		...[0, 0, 0, 0],
	);

/** The application segments with the kind of file, the colour profile and the colour transform. */
const JPEG_LOOK: ReadonlySet<number> = new Set([0xe0, 0xe2, 0xee]);

function plainJpeg(bytes: Uint8Array): Uint8Array | undefined {
	const view = viewOf(bytes);
	if (bytes.length < 4 || view.getUint16(0) !== 0xffd8) return undefined;
	const pieces = [bytes.subarray(0, 2)];
	for (let at = 2; at + 4 <= bytes.length;) {
		if (bytes[at] !== 0xff) return undefined;
		const marker = bytes[at + 1]!;
		if (marker === 0xff) {
			at += 1;
			continue;
		}
		const end = at + 2 + view.getUint16(at + 2);
		if (end > bytes.length) return undefined;
		const isAbout = (marker >= 0xe0 && marker <= 0xef && !JPEG_LOOK.has(marker)) || marker === 0xfe;
		const segment = bytes.subarray(at, end);
		const orientation = marker === 0xe1 ? orientationOf(segment) : undefined;
		if (orientation) pieces.push(orientationSegment(orientation));
		else if (!isAbout) pieces.push(segment);
		// The picture itself: from here to the end.
		if (marker === 0xda) return join([...pieces, bytes.subarray(end)]);
		at = end;
	}
	return undefined;
}

/** Editors keep the name of the document, its title and its author in a drawing. */
const ABOUT_SVG = /<(?:\w+:)?metadata|<(?:\w+:)?title|<!--|docname|export-filename/iu;

function plainSvg(bytes: Uint8Array): Uint8Array | undefined {
	const text = new TextDecoder().decode(bytes);
	return ABOUT_SVG.test(text) || namesPath(text) ? undefined : bytes;
}

const READERS: Readonly<Record<string, (bytes: Uint8Array) => Uint8Array | undefined>> = {
	'image/png': plainPng,
	'image/jpeg': plainJpeg,
	'image/svg+xml': plainSvg,
};

/** `bytes` as a picture and nothing else; `undefined` when that cannot be told. */
export function plainPicture(type: string, bytes: Uint8Array): Uint8Array | undefined {
	const plain = Object.hasOwn(READERS, type) ? READERS[type]!(bytes) : undefined;
	return plain && !bytesNamePath(plain) ? plain : undefined;
}
