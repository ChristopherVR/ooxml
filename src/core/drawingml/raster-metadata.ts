// What a re-encoded picture must keep besides its pixels: the colour profile its samples are in and
// the Exif orientation viewers turn it by. The pixels are resampled as stored, in their own colours
// and order, so both are carried over as they are and every program shows the picture as before.
// Loaded when a picture is compressed, not with the entry points that can.
import { unzlibSync, zlibSync } from 'fflate';
import { pngChunks, type DecodedRaster } from './raster-decode';
import { joinBytes as join } from './join-bytes';
import { pngChunk } from './raster-encode';

export interface RasterMetadata {
	/** The Exif orientation (2 to 8) when the picture is stored turned or mirrored. */
	orientation?: number;
	/** The ICC profile of the stored samples. */
	profile?: Uint8Array;
	/** The PNG chunks that describe the colours, written back to a PNG as they are. */
	colourChunks?: { type: string; data: Uint8Array }[];
	/** The profile cannot describe the RGB samples the encoders write, or cannot be read. */
	foreignProfile?: true;
}

const MAX_PROFILE_BYTES = 4 * 1024 * 1024;
const ICC = 'ICC_PROFILE\0';
const ICC_PART_BYTES = 65_519;
const PNG_COLOUR = new Set(['iCCP', 'sRGB', 'gAMA', 'cHRM']);

const text = (bytes: Uint8Array, from: number, length: number) =>
	String.fromCharCode(...bytes.subarray(from, from + length));

/** The orientation a TIFF header's first directory gives, when it is not the plain one. */
function tiffOrientation(tiff: Uint8Array): number | undefined {
	if (tiff.length < 14) return undefined;
	const view = new DataView(tiff.buffer, tiff.byteOffset, tiff.byteLength);
	const little = view.getUint16(0) === 0x4949;
	if (!little && view.getUint16(0) !== 0x4d4d) return undefined;
	const directory = view.getUint32(4, little);
	if (directory + 2 > tiff.length) return undefined;
	const count = view.getUint16(directory, little);
	for (let index = 0; index < count; index++) {
		const at = directory + 2 + index * 12;
		if (at + 12 > tiff.length) return undefined;
		if (view.getUint16(at, little) !== 0x112) continue;
		const value = view.getUint16(at + 8, little);
		return value > 1 && value <= 8 ? value : undefined;
	}
	return undefined;
}

function withProfile(out: RasterMetadata, profile: Uint8Array | undefined): RasterMetadata {
	// The encoders write RGB, which only an RGB profile describes.
	if (!profile || profile.length < 128 || text(profile, 16, 4) !== 'RGB ')
		out.foreignProfile = true;
	else out.profile = profile;
	return out;
}

function jpegMetadata(bytes: Uint8Array): RasterMetadata {
	const out: RasterMetadata = {};
	const parts: (Uint8Array | undefined)[] = [];
	let count = 0;
	for (let at = 2; at + 4 <= bytes.length && bytes[at] === 0xff;) {
		const marker = bytes[at + 1]!;
		if (marker === 0xff) {
			at++;
			continue;
		}
		if (marker === 0xda || marker === 0xd9) break;
		const end = at + 2 + ((bytes[at + 2]! << 8) | bytes[at + 3]!);
		const data = bytes.subarray(at + 4, end);
		if (marker === 0xe1 && text(data, 0, 6) === 'Exif\0\0') {
			const orientation = tiffOrientation(data.subarray(6));
			if (orientation) out.orientation ??= orientation;
		} else if (marker === 0xe2 && text(data, 0, ICC.length) === ICC) {
			count = data[13] ?? 0;
			parts[(data[12] ?? 0) - 1] = data.subarray(14);
		}
		at = Math.max(end, at + 4);
	}
	if (!parts.length && !count) return out;
	const whole = Array.from({ length: count }, (_, index) => parts[index]);
	const complete = count > 0 && parts.length === count && whole.every((part) => part !== undefined);
	return withProfile(out, complete ? join(whole as Uint8Array[]) : undefined);
}

function pngMetadata(bytes: Uint8Array): RasterMetadata {
	const out: RasterMetadata = {};
	const chunks = pngChunks(bytes);
	const colours = chunks.filter(({ type }) => PNG_COLOUR.has(type));
	if (colours.length) out.colourChunks = colours;
	const exif = chunks.find(({ type }) => type === 'eXIf');
	const orientation = exif && tiffOrientation(exif.data);
	if (orientation) out.orientation = orientation;
	const icc = colours.find(({ type }) => type === 'iCCP');
	if (!icc) return out;
	// A name of at most 79 bytes, its end, the compression method, then the packed profile.
	const name = icc.data.subarray(0, 80).indexOf(0);
	let profile: Uint8Array | undefined;
	if (name >= 0 && icc.data[name + 1] === 0)
		try {
			const unpacked = unzlibSync(icc.data.subarray(name + 2), {
				out: new Uint8Array(profileSize(icc.data.subarray(name + 2)) + 1),
			});
			profile = unpacked;
		} catch {
			// Damaged, or larger than it says it is: the picture is left alone.
		}
	return withProfile(out, profile);
}

/** The size a packed profile gives in its own header, read without unpacking the rest. */
function profileSize(packed: Uint8Array): number {
	let size = 0;
	try {
		size = new DataView(unzlibSync(packed, { out: new Uint8Array(4) }).buffer).getUint32(0);
	} catch {
		return 0;
	}
	return size <= MAX_PROFILE_BYTES ? size : 0;
}

/** Reads what {@link withRasterMetadata} keeps. `bytes` passed `inspectRasterImageStructure`. */
export const rasterMetadata = (
	bytes: Uint8Array,
	mimeType: 'image/jpeg' | 'image/png',
): RasterMetadata => (mimeType === 'image/jpeg' ? jpegMetadata(bytes) : pngMetadata(bytes));

/** The stored pixels of a picture with Exif `orientation` in the order viewers show them. */
export function uprightRaster(stored: DecodedRaster, orientation: number): DecodedRaster {
	const swapped = orientation >= 5;
	const width = swapped ? stored.height : stored.width;
	const height = swapped ? stored.width : stored.height;
	const fromRight =
		orientation === 2 || orientation === 3 || orientation === 7 || orientation === 8;
	const fromBottom =
		orientation === 3 || orientation === 4 || orientation === 6 || orientation === 7;
	const rgb = new Uint8Array(width * height * 3);
	const alpha = stored.alpha && new Uint8Array(width * height);
	for (let y = 0, to = 0; y < height; y++)
		for (let x = 0; x < width; x++, to++) {
			const along = swapped ? y : x;
			const down = swapped ? x : y;
			const column = fromRight ? stored.width - 1 - along : along;
			const row = fromBottom ? stored.height - 1 - down : down;
			const from = row * stored.width + column;
			rgb[to * 3] = stored.rgb[from * 3]!;
			rgb[to * 3 + 1] = stored.rgb[from * 3 + 1]!;
			rgb[to * 3 + 2] = stored.rgb[from * 3 + 2]!;
			if (alpha) alpha[to] = stored.alpha![from]!;
		}
	return { width, height, rgb, ...(alpha && { alpha }) };
}

function segment(marker: number, data: Uint8Array): Uint8Array {
	const size = data.length + 2;
	return join([Uint8Array.of(0xff, marker, size >> 8, size & 255), data]);
}
const ascii = (value: string) => Uint8Array.from(value, (char) => char.charCodeAt(0));

/** A little-endian TIFF header with one entry, the orientation (a SHORT). */
const orientationTiff = (orientation: number) =>
	Uint8Array.of(
		...[0x49, 0x49, 42, 0, 8, 0, 0, 0, 1, 0, 0x12, 1, 3, 0, 1, 0, 0, 0],
		...[orientation, 0, 0, 0, 0, 0, 0, 0],
	);

function profileSegments(profile: Uint8Array): Uint8Array[] {
	const count = Math.ceil(profile.length / ICC_PART_BYTES);
	return Array.from({ length: count }, (_, index) =>
		segment(
			0xe2,
			join([
				ascii(ICC),
				Uint8Array.of(index + 1, count),
				profile.subarray(index * ICC_PART_BYTES, (index + 1) * ICC_PART_BYTES),
			]),
		),
	);
}

/** The newly encoded `image` with `metadata` in place of whatever its encoder wrote of the kind. */
export function withRasterMetadata(
	image: Uint8Array,
	mimeType: 'image/jpeg' | 'image/png',
	metadata: RasterMetadata,
): Uint8Array {
	if (mimeType === 'image/png') {
		const colours =
			metadata.colourChunks ??
			(metadata.profile
				? [{ type: 'iCCP', data: join([ascii('ICC\0\0'), zlibSync(metadata.profile)]) }]
				: []);
		const added = metadata.orientation
			? [...colours, { type: 'eXIf', data: orientationTiff(metadata.orientation) }]
			: colours;
		if (!added.length) return image;
		const kept = pngChunks(image).filter(({ type }) => !PNG_COLOUR.has(type));
		const [header, ...rest] = kept.map(({ type, data }) => pngChunk(type, data));
		return join([
			image.subarray(0, 8),
			header!,
			...added.map(({ type, data }) => pngChunk(type, data)),
			...rest,
		]);
	}
	if (!metadata.orientation && !metadata.profile) return image;
	// The encoder's JFIF segment stays first; a profile or Exif of its own gives way.
	const parts = [image.subarray(0, 2)];
	let at = 2;
	const added = [
		...(metadata.orientation
			? [segment(0xe1, join([ascii('Exif\0\0'), orientationTiff(metadata.orientation)]))]
			: []),
		...(metadata.profile ? profileSegments(metadata.profile) : []),
	];
	while (image[at] === 0xff && image[at + 1]! >= 0xe0 && image[at + 1]! <= 0xef) {
		const end = at + 2 + ((image[at + 2]! << 8) | image[at + 3]!);
		if (image[at + 1] !== 0xe1 && image[at + 1] !== 0xe2) parts.push(image.subarray(at, end));
		at = end;
	}
	return join([...parts, ...added, image.subarray(at)]);
}
