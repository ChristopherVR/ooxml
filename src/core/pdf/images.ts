/**
 * PDF images (XObjects and inline images) as pictures a document can hold: a DCT (JPEG) image
 * passes through as it is (a CMYK one with its Adobe marker set to keep the PDF's colours), unless
 * a soft or stencil mask has to become its alpha, when a grey or RGB one is decoded to a PNG;
 * samples (1 to 16 bits, Flate, LZW, run length or CCITT fax coded) in any colour space this
 * reader knows become a PNG, with the /Decode array applied and the soft mask, stencil mask or
 * colour key as its alpha. JPEG 2000 images are decoded to samples first (`jpx-image.ts`),
 * JBIG2 images to 1-bit samples (`jbig2-pdf.ts`).
 */
import { encodePng } from '../drawingml/raster-encode';
import { jpegComponents } from '../drawingml/jpeg-components';
import { decodeCcitt } from './ccitt';
import type { PdfDocument } from './document';
import { colorSpace, gray, rgb as rgbSpace, type ColorSpace } from './image-color';
import { cmykJpegForDocument } from './jpeg-cmyk';
import type { jbig2Samples as decodeJbig2Samples } from './jbig2-pdf';
import type { jpxSamples as decodeJpxSamples } from './jpx-image';
import { PdfLimitError, streamFilters } from './filters';
import { isNumber, PdfStream, type PdfDict, type PdfValue } from './objects';
import type { PdfPageImage } from './page-content';

const MAX_PIXELS = 40_000_000;

type Decoded = { bytes: Uint8Array; imageFilter?: { name: string; parms: PdfDict | undefined } };

/** Where an image's dictionary and data come from (an XObject stream or an inline image). */
export interface ImageSource {
	dict: PdfDict;
	data(): Promise<Decoded>;
	/** Colour spaces named in the resources (inline images may use them). */
	named?: (name: string) => Promise<PdfValue | undefined>;
}

export interface ImageOptions {
	/** The fill colour a stencil mask paints, `#rrggbb`. */
	fill?: string;
	/** The picture work the page may still ask for; each decoded image is charged to it. */
	budget?: { left: number };
}

/** Work charged for each pixel: the colour conversion plus the PNG encode of the result. */
export const PIXEL_WORK = 6;

/** The picture work one page may ask for in all (about 100 million pixels). */
export const PAGE_IMAGE_WORK = 300_000_000;

/** Charges `cost` to the document and the page; false once either has nothing left. */
function charge(document: PdfDocument, options: ImageOptions, cost: number): boolean {
	document.work.imageLeft -= cost;
	if (options.budget) options.budget.left -= cost;
	return document.work.imageLeft >= 0 && (options.budget?.left ?? 0) >= 0;
}

// JBIG2 and JPEG 2000 are rare in the PDFs people open and their decoders are most of the reader,
// so they load only when an image uses them.
const jbig2Samples: typeof decodeJbig2Samples = async (...args) =>
	(await import('./jbig2-pdf')).jbig2Samples(...args);
const jpxSamples: typeof decodeJpxSamples = async (...args) =>
	(await import('./jpx-image')).jpxSamples(...args);

export const streamSource = (document: PdfDocument, stream: PdfStream): ImageSource => ({
	dict: stream.dict,
	data: () => document.streamData(stream),
});

/** The samples of decoded image data (CCITT fax and JBIG2 decoded here), or why there are none. */
async function samples(
	document: PdfDocument,
	decoded: Decoded,
	width: number,
	height: number,
): Promise<{ bytes: Uint8Array; fax: boolean } | string> {
	const filter = decoded.imageFilter;
	if (!filter) return { bytes: decoded.bytes, fax: false };
	if (filter.name === 'JBIG2Decode')
		return jbig2Samples(document, decoded.bytes, filter.parms, width, height);
	if (filter.name === 'CCITTFaxDecode') {
		const parm = (key: string) => filter.parms?.get(key);
		const number = (key: string, fallback: number) => {
			const value = parm(key);
			return isNumber(value) ? value : fallback;
		};
		const bytes = decodeCcitt(
			decoded.bytes,
			{
				k: number('K', 0),
				columns: number('Columns', width),
				rows: number('Rows', 0) || height,
				encodedByteAlign: parm('EncodedByteAlign') === true,
				blackIs1: parm('BlackIs1') === true,
			},
			document.limits.maxStreamBytes,
		);
		return { bytes, fax: true };
	}
	return `its ${filter.name.replace(/Decode$/, '')} compression is not supported`;
}

/** Per component, a table from the raw sample to its 0..255 value (or palette index). */
function lookups(
	decode: PdfValue | undefined,
	components: number,
	bpc: number,
	hival: number | undefined,
): Uint8Array[] {
	const max = bpc === 16 ? 255 : (1 << bpc) - 1;
	const numbers = Array.isArray(decode) && decode.every(isNumber) ? (decode as number[]) : [];
	return Array.from({ length: components }, (_, c) => {
		const low = numbers.length >= 2 * components ? numbers[2 * c]! : 0;
		const high =
			numbers.length >= 2 * components ? numbers[2 * c + 1]! : hival === undefined ? 1 : max;
		const table = new Uint8Array(max + 1);
		for (let raw = 0; raw <= max; raw++) {
			const value = low + (raw * (high - low)) / max;
			table[raw] =
				hival === undefined
					? Math.min(255, Math.max(0, Math.round(value * 255)))
					: Math.min(hival, Math.max(0, Math.round(value)));
		}
		return table;
	});
}

/** Reads raw sample `component` of pixel (x, y) from packed rows (16-bit samples by their high byte). */
function reader(data: Uint8Array, width: number, components: number, bpc: number) {
	const stride = Math.ceil((width * components * bpc) / 8);
	return (x: number, y: number, component: number): number => {
		const index = x * components + component;
		if (bpc === 8) return data[y * stride + index] ?? 0;
		if (bpc === 16) return data[y * stride + index * 2] ?? 0;
		const bit = index * bpc;
		const byte = data[y * stride + (bit >> 3)] ?? 0;
		return (byte >> (8 - bpc - (bit & 7))) & ((1 << bpc) - 1);
	};
}

/** A mask image as an alpha plane at the image's size (nearest sample), or undefined. */
async function maskPlane(
	document: PdfDocument,
	mask: PdfStream,
	width: number,
	height: number,
	stencil: boolean,
): Promise<Uint8Array | undefined> {
	const get = (key: string) => document.resolve(mask.dict.get(key));
	const mw = await get('Width');
	const mh = await get('Height');
	if (!isNumber(mw) || !isNumber(mh) || mw < 1 || mh < 1 || mw * mh > MAX_PIXELS) return undefined;
	const decoded = await document.streamData(mask);
	const jpx =
		decoded.imageFilter?.name === 'JPXDecode'
			? await jpxSamples(document, mask, decoded.bytes, mw, mh, true)
			: undefined;
	const raw = jpx
		? typeof jpx === 'string'
			? jpx
			: { bytes: jpx.bytes, fax: false }
		: await samples(document, decoded, mw, mh);
	if (typeof raw === 'string') return undefined;
	const bpcValue = await get('BitsPerComponent');
	const bpc = jpx ? 8 : stencil || raw.fax ? 1 : isNumber(bpcValue) ? bpcValue : 8;
	if (![1, 2, 4, 8, 16].includes(bpc)) return undefined;
	const table = lookups(jpx && !stencil ? undefined : await get('Decode'), 1, bpc, undefined)[0]!;
	const read = reader(raw.bytes, mw, 1, bpc);
	const alpha = new Uint8Array(width * height);
	for (let y = 0; y < height; y++) {
		const my = Math.min(mh - 1, Math.floor((y * mh) / height));
		for (let x = 0; x < width; x++) {
			const value = table[read(Math.min(mw - 1, Math.floor((x * mw) / width)), my, 0)]!;
			// A stencil paints where its sample is 0 (after /Decode); a soft mask is the alpha.
			alpha[y * width + x] = stencil ? (value === 0 ? 255 : 0) : value;
		}
	}
	return alpha;
}

const parseHex = (color: string | undefined): [number, number, number] => {
	const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color ?? '');
	return match
		? ([1, 2, 3].map((index) => parseInt(match[index]!, 16)) as [number, number, number])
		: [0, 0, 0];
};

/** The picture an image XObject holds. */
export function readImage(
	document: PdfDocument,
	stream: PdfStream,
	box: { x: number; y: number; width: number; height: number },
	options: ImageOptions = {},
): Promise<PdfPageImage> {
	return decodeImage(document, streamSource(document, stream), box, options);
}

/** The picture of an image source. */
export async function decodeImage(
	document: PdfDocument,
	source: ImageSource,
	box: { x: number; y: number; width: number; height: number },
	options: ImageOptions = {},
): Promise<PdfPageImage> {
	const get = (key: string) => document.resolve(source.dict.get(key));
	const width = await get('Width');
	const height = await get('Height');
	const base = {
		...box,
		pixelWidth: isNumber(width) ? width : 0,
		pixelHeight: isNumber(height) ? height : 0,
	};
	const unsupported = (reason: string): PdfPageImage => ({
		...base,
		format: 'unsupported',
		reason,
	});
	if (!isNumber(width) || !isNumber(height) || width < 1 || height < 1)
		return unsupported('it has no size');
	if (width * height > MAX_PIXELS) return unsupported('it is larger than the size limit');
	if (document.work.imageLeft < 0 || (options.budget && options.budget.left < 0))
		return unsupported('the page has more picture data than can be read');
	// Once the JPEG allowance is spent a JPEG is refused, so it is not even inflated.
	// The same normalisation the decoder applies: the /F key and the abbreviations count.
	if (document.work.jpegBytesLeft < 0 && streamFilters(source.dict).at(-1)?.name === 'DCTDecode')
		return unsupported('the document has more JPEG data than can be kept');
	let decoded: Decoded;
	try {
		decoded = await source.data();
	} catch (error) {
		// What a stream inflated to before the limit refused it was work all the same; a corrupt
		// stream costs no more than the work it really did.
		if (error instanceof PdfLimitError) document.work.bytesLeft -= document.limits.maxStreamBytes;
		throw error;
	}
	const decode = await get('Decode');
	if (decoded.imageFilter?.name === 'DCTDecode') {
		// The bytes stay in the page's list as they are, so they are charged to the document.
		document.work.jpegBytesLeft -= decoded.bytes.length;
		if (document.work.jpegBytesLeft < 0)
			return unsupported('the document has more JPEG data than can be kept');
		const components = jpegComponents(decoded.bytes);
		if (components === 1 || components === 3) {
			const masked = await maskedJpeg(document, source, decoded.bytes, width, height, options);
			if (typeof masked === 'string') return unsupported(masked);
			return masked
				? { ...base, format: 'png', data: masked }
				: { ...base, format: 'jpeg', data: decoded.bytes };
		}
		if (components !== 4) return unsupported('its JPEG data could not be read');
		const inverted = Array.isArray(decode) && decode[0] === 1 && decode[1] === 0;
		const data = cmykJpegForDocument(decoded.bytes, inverted);
		return data
			? { ...base, format: 'jpeg', data }
			: unsupported('it is a YCCK JPEG whose colours would need decoding');
	}
	// Samples cost their bytes, then every pixel is converted and the result PNG encoded, all
	// charged up front (a JPEG passes through as it is), so distinct bombs stop at the allowance.
	if (!charge(document, options, decoded.bytes.length + width * height * PIXEL_WORK))
		return unsupported('the page has more picture data than can be read');
	const jpx =
		decoded.imageFilter?.name === 'JPXDecode'
			? await jpxSamples(document, source, decoded.bytes, width, height)
			: undefined;
	if (typeof jpx === 'string') return unsupported(jpx);
	const raw = jpx
		? { bytes: jpx.bytes, fax: false }
		: await samples(document, decoded, width, height);
	if (typeof raw === 'string') return unsupported(raw);
	const imageMask = (await get('ImageMask')) === true;
	const bpcValue = await get('BitsPerComponent');
	const bpc = jpx ? 8 : imageMask || raw.fax ? 1 : isNumber(bpcValue) ? bpcValue : 8;
	if (![1, 2, 4, 8, 16].includes(bpc)) return unsupported('its sample size is not supported');
	const space: ColorSpace | undefined = jpx
		? jpx.space
		: imageMask
			? gray
			: await colorSpace(document, source.dict.get('ColorSpace'), source.named);
	if (!space) return unsupported('its colour space is not supported');
	// JPEG 2000 data ignores /Decode unless it is an image mask (ISO 32000-1 Table 89).
	const tables = lookups(
		jpx && !imageMask ? undefined : decode,
		space.components,
		bpc,
		space.hival,
	);
	const read = reader(raw.bytes, width, space.components, bpc);
	const out = new Uint8Array(width * height * 3);
	const pixel: number[] = [];
	const colorKey = await get('Mask');
	const keyRanges =
		Array.isArray(colorKey) && colorKey.length >= 2 * space.components && colorKey.every(isNumber)
			? (colorKey as number[])
			: undefined;
	let alpha: Uint8Array | undefined =
		jpx?.alpha ?? (keyRanges || imageMask ? new Uint8Array(width * height) : undefined);
	const fill = parseHex(options.fill);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const index = y * width + x;
			let keyed = !!keyRanges;
			for (let c = 0; c < space.components; c++) {
				const sample = read(x, y, c);
				if (keyed && (sample < keyRanges![2 * c]! || sample > keyRanges![2 * c + 1]!))
					keyed = false;
				pixel[c] = tables[c]![sample]!;
			}
			if (imageMask) {
				out.set(fill, index * 3);
				alpha![index] = pixel[0] === 0 ? 255 : 0;
				continue;
			}
			space.toRgb(pixel, out, index * 3);
			if (keyRanges) alpha![index] = keyed ? 0 : 255;
		}
	const mask = await get('SMask');
	const stencil = await get('Mask');
	if (!imageMask && mask instanceof PdfStream) {
		alpha = (await maskPlane(document, mask, width, height, false)) ?? alpha;
		const matte = await document.resolve(mask.dict.get('Matte'));
		if (alpha && Array.isArray(matte) && matte.length === space.components && matte.every(isNumber))
			unpremultiply(out, alpha, matte as number[], space);
	} else if (!imageMask && stencil instanceof PdfStream)
		alpha = (await maskPlane(document, stencil, width, height, true)) ?? alpha;
	return { ...base, format: 'png', data: encodePng(width, height, out, alpha) };
}

/**
 * A 1- or 3-component JPEG with a soft or stencil mask as a PNG with that mask as its alpha (a
 * JPEG cannot carry one), undefined to keep the JPEG as it is (no mask, or a mask or JPEG that
 * cannot be read), or why the page cannot afford the decode.
 */
async function maskedJpeg(
	document: PdfDocument,
	source: ImageSource,
	bytes: Uint8Array,
	width: number,
	height: number,
	options: ImageOptions,
): Promise<Uint8Array | string | undefined> {
	const get = (key: string) => document.resolve(source.dict.get(key));
	const soft = await get('SMask');
	const stencil = await get('Mask');
	const mask =
		soft instanceof PdfStream ? soft : stencil instanceof PdfStream ? stencil : undefined;
	if (!mask || (await get('ImageMask')) === true) return undefined;
	const pixels = await import('./jpeg-pixels');
	// Too large to decode within the raster limits: kept as the JPEG it is, opaque.
	if (!pixels.decodable(width, height)) return undefined;
	// Decoding the JPEG, reading the mask and encoding the PNG are charged like any sampled image.
	if (!charge(document, options, width * height * PIXEL_WORK))
		return 'the page has more picture data than can be read';
	const rgb = await pixels.jpegPixels(bytes, width, height);
	if (!rgb) return undefined;
	const alpha = await maskPlane(document, mask, width, height, mask !== soft);
	if (!alpha) return undefined;
	const matte = mask === soft ? await document.resolve(mask.dict.get('Matte')) : undefined;
	const space = jpegComponents(bytes) === 1 ? gray : rgbSpace;
	if (Array.isArray(matte) && matte.length === space.components && matte.every(isNumber))
		unpremultiply(rgb, alpha, matte as number[], space);
	return encodePng(width, height, rgb, alpha);
}

/** Undoes the premultiplication of a soft mask's /Matte colour: c = m + (c' - m) / a. */
function unpremultiply(out: Uint8Array, alpha: Uint8Array, matte: number[], space: ColorSpace) {
	const color = new Uint8Array(3);
	space.toRgb(
		matte.map((value) => Math.round(Math.min(1, Math.max(0, value)) * 255)),
		color,
		0,
	);
	for (let index = 0; index < alpha.length; index++) {
		const a = alpha[index]! / 255;
		if (a <= 0) continue;
		for (let c = 0; c < 3; c++) {
			const at = index * 3 + c;
			out[at] = Math.min(255, Math.max(0, Math.round(color[c]! + (out[at]! - color[c]!) / a)));
		}
	}
}
