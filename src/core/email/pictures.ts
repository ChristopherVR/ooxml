// The pictures of a mail body: `cid:` attachments and `data:` URLs, PNG, JPEG, the first frame of a
// GIF, and BMP, TIFF, EMF and WMF prepared before layout. Nothing is fetched.

import { decodeBase64 } from '../digest/base64';
import { decodeGifFirstFrame } from '../drawingml/gif-decode';
import { decodeLegacyRaster, rasterOfRgba } from '../drawingml/legacy-raster';
import type { DecodedRaster } from '../drawingml/raster-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { PdfImageResource } from '../pdf/write/index';
import type { Slice } from './layout-ops';
import type { EmailAttachment } from './model';
import { AttachedPictures, isVisible } from './shown-pictures';
import type { PdfWriter } from './pdf-flow';

const MAX_DATA_URL = 12 * 1024 * 1024;
/** A drawing has no pixels of its own. */
const LARGE = { width: Infinity, height: Infinity };
const MISSING = 'A missing, damaged or unsupported picture is shown by its description.';

export function isBmpOrTiff(bytes: Uint8Array): boolean {
	return (
		(bytes[0] === 0x42 && bytes[1] === 0x4d) ||
		(bytes[0] === bytes[1] && (bytes[0] === 0x49 || bytes[0] === 0x4d))
	);
}

export async function legacyResource(bytes: Uint8Array): Promise<PdfImageResource | undefined> {
	const raster = await decodeLegacyRaster(bytes);
	return raster && asResource(raster);
}

function asResource({ width, height, rgb, alpha }: DecodedRaster): PdfImageResource {
	return { width, height, data: rgb, ...(alpha && { alpha: { data: alpha } }) };
}

/** A GIF's first frame as an image resource with its transparency, or `undefined`. */
function gifResource(bytes: Uint8Array): PdfImageResource | undefined {
	if (bytes.length > RASTER_IMAGE_LIMITS.maxImageBytes || bytes[0] !== 0x47 || bytes[1] !== 0x49)
		return undefined;
	try {
		if (inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS).mimeType !== 'image/gif')
			return undefined;
	} catch {
		return undefined;
	}
	const gif = decodeGifFirstFrame(bytes);
	if (!gif || gif.rgba.length !== gif.width * gif.height * 4) return undefined;
	return asResource(rasterOfRgba(gif.width, gif.height, gif.rgba));
}

export class PictureResolver {
	readonly #attached: AttachedPictures;
	/** The attached files behind each picture. */
	readonly #files = new Map<PdfImageResource, EmailAttachment[]>();
	readonly #cache = new Map<string, PdfImageResource | undefined>();
	constructor(
		readonly writer: PdfWriter,
		attachments: readonly EmailAttachment[],
		readonly omitted: Map<string, string>,
	) {
		this.#attached = new AttachedPictures(attachments);
	}
	resolve(src: string): PdfImageResource | undefined {
		if (this.#cache.has(src)) return this.#cache.get(src);
		let resource: PdfImageResource | undefined;
		if (/^cid:/i.test(src)) {
			const attachment = this.#attached.byId(src);
			resource = attachment ? this.#picture(attachment.bytes) : undefined;
			if (!resource) this.omitted.set('picture', MISSING);
		} else if (/^data:/i.test(src)) {
			resource = this.#dataPicture(src);
			if (!resource) this.omitted.set('picture', MISSING);
		} else if (src) {
			this.omitted.set(
				'remote-picture',
				'Pictures on the web are not downloaded; their descriptions are printed instead.',
			);
		}
		if (resource) this.#files.set(resource, this.#attached.files(src));
		if (this.#cache.size < 1000) this.#cache.set(src, resource);
		return resource;
	}
	/** Local pictures that may need asynchronous decoding before layout. */
	deferredBytes(src: string): Uint8Array | undefined {
		if (/^cid:/i.test(src)) return this.#attached.byId(src)?.bytes;
		const data = /^data:image\/(?:x-)?(?:[ew]mf|bmp|tiff?);base64,/i.exec(src);
		if (!data || src.length > MAX_DATA_URL) return undefined;
		return decodeBase64(src.slice(data[0].length).replace(/\s+/g, '')) ?? undefined;
	}
	/** Takes `resource` as the picture at `src`. */
	seed(src: string, resource: PdfImageResource): void {
		this.#files.set(resource, this.#attached.files(src));
		this.#cache.set(src, resource);
	}
	/** The attached files that the laid-out body draws large enough to be seen. */
	shown(slices: readonly Slice[], scale: number): Set<EmailAttachment> {
		const shown = new Set<EmailAttachment>();
		const add = (resource: PdfImageResource) => {
			for (const file of this.#files.get(resource) ?? []) shown.add(file);
		};
		for (const { ops } of slices)
			for (const op of ops) {
				if (op.kind === 'image' || op.kind === 'backdrop') {
					const { w, h } = op.kind === 'image' ? op : op.tile;
					if (isVisible(w * scale, h * scale, op.resource)) add(op.resource);
				} else if (op.kind === 'drawing' && isVisible(op.w * scale, op.h * scale, LARGE))
					for (const image of op.drawing.images.values()) add(image);
			}
		return shown;
	}
	#dataPicture(src: string): PdfImageResource | undefined {
		const gif = /^data:image\/gif;base64,/i.exec(src);
		if (!gif) return this.writer.pdfDataPictureResource(src);
		if (src.length > MAX_DATA_URL) return undefined;
		const bytes = decodeBase64(src.slice(gif[0].length).replace(/\s+/g, ''));
		return bytes && gifResource(bytes);
	}
	#picture(bytes: Uint8Array): PdfImageResource | undefined {
		try {
			return this.writer.pdfPictureResource(bytes) ?? gifResource(bytes);
		} catch {
			return gifResource(bytes);
		}
	}
}
