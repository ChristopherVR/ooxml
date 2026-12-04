// The pictures of a mail body: `cid:` attachments and `data:` URLs, PNG, JPEG and the first frame
// of a GIF. Nothing is fetched: a picture on the web is reported and its description printed.

import { decodeBase64 } from '../digest/base64';
import { decodeGifFirstFrame } from '../drawingml/gif-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { PdfImageResource } from '../pdf/write/index';
import type { EmailAttachment } from './model';
import type { PdfWriter } from './pdf-flow';

const MISSING = 'A picture that is missing or not PNG, JPEG or GIF is shown by its description.';

/** A GIF's first frame as an image resource with its transparency, or `undefined`. */
export function gifResource(bytes: Uint8Array): PdfImageResource | undefined {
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
	const pixels = gif.width * gif.height;
	const rgb = new Uint8Array(pixels * 3);
	const alpha = new Uint8Array(pixels);
	let transparent = false;
	for (let pixel = 0; pixel < pixels; pixel++) {
		rgb[pixel * 3] = gif.rgba[pixel * 4]!;
		rgb[pixel * 3 + 1] = gif.rgba[pixel * 4 + 1]!;
		rgb[pixel * 3 + 2] = gif.rgba[pixel * 4 + 2]!;
		alpha[pixel] = gif.rgba[pixel * 4 + 3]!;
		if (alpha[pixel] !== 255) transparent = true;
	}
	return {
		width: gif.width,
		height: gif.height,
		data: rgb,
		...(transparent && { alpha: { data: alpha } }),
	};
}

export class PictureResolver {
	readonly #byId = new Map<string, EmailAttachment>();
	readonly #cache = new Map<string, PdfImageResource | undefined>();
	constructor(
		readonly writer: PdfWriter,
		attachments: readonly EmailAttachment[],
		readonly omitted: Map<string, string>,
	) {
		for (const attachment of attachments)
			if (attachment.contentId) this.#byId.set(attachment.contentId.toLowerCase(), attachment);
	}
	resolve(src: string): PdfImageResource | undefined {
		if (this.#cache.has(src)) return this.#cache.get(src);
		let resource: PdfImageResource | undefined;
		if (/^cid:/i.test(src)) {
			let id = src.slice(4);
			try {
				id = decodeURIComponent(id);
			} catch {
				// Keep the id as written.
			}
			const attachment = this.#byId.get(id.toLowerCase());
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
		if (this.#cache.size < 1000) this.#cache.set(src, resource);
		return resource;
	}
	#dataPicture(src: string): PdfImageResource | undefined {
		const gif = /^data:image\/gif;base64,/i.exec(src);
		if (!gif) return this.writer.pdfDataPictureResource(src);
		if (src.length > 12 * 1024 * 1024) return undefined;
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
