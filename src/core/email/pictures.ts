// The pictures of a mail body: `cid:` attachments and `data:` URLs, PNG, JPEG and the first frame
// of a GIF. Nothing is fetched: a picture on the web is reported and its description printed.

import { decodeBase64 } from '../digest/base64';
import { decodeGifFirstFrame } from '../drawingml/gif-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { PdfImageResource } from '../pdf/write/index';
import type { Slice } from './layout-ops';
import type { EmailAttachment } from './model';
import { AttachedPictures, isVisible } from './shown-pictures';
import type { PdfWriter } from './pdf-flow';

/** A drawing has no pixels of its own. */
const LARGE = { width: Infinity, height: Infinity };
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
