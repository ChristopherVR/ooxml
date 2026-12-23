import { sha256 } from '../../digest/sha256';
import {
	MAX_PICTURE_EDIT_BYTES,
	readPictureRasterHeader,
} from '../../drawingml/picture-raster-header';
import { readSuppliedPicture } from '../raster-picture';
import type { InlineImage, PendingMediaPart } from '../model';

export interface MergePicture {
	/** PNG or JPEG supplied by the caller. Never a URL or a file path. */
	readonly bytes: Uint8Array;
	readonly widthPx?: number;
	readonly heightPx?: number;
	readonly altText?: string;
}

/** The pixels a `width` or `height` of HTML gives. */
export function dimension(raw: string | undefined) {
	if (!raw || !/^\s*\d+(?:\.\d+)?(?:px)?\s*$/i.test(raw)) return;
	const size = Number.parseFloat(raw);
	return size > 0 && size <= 8192 ? size : undefined;
}

/** One media part per picture, even if many region rows include it. The
 * relationship id is allocated by the destination story when saved. */
export class MergePictures {
	readonly media = new Map<string, PendingMediaPart>();
	private remaining = MAX_PICTURE_EDIT_BYTES;
	private readonly inline = new Map<string, InlineImage | undefined>();
	private readonly seen = new WeakMap<Uint8Array, InlineImage>();

	#image(bytes: Uint8Array): InlineImage | undefined {
		const existing = this.seen.get(bytes);
		if (existing) return existing;
		if (!bytes.length || bytes.length > MAX_PICTURE_EDIT_BYTES) return;
		const snapshot = new Uint8Array(bytes);
		const header = readPictureRasterHeader(snapshot.buffer);
		if (!header) return;
		const hash = Array.from(sha256(snapshot), (b) => b.toString(16).padStart(2, '0')).join('');
		const ext = header.type === 'image/png' ? 'png' : 'jpeg';
		const partName = `word/media/merge-${hash}.${ext}`;
		if (!this.media.has(partName)) {
			if (this.media.size >= 1024 || this.remaining < snapshot.length)
				throw new RangeError('Merge pictures exceed the document limit.');
			this.remaining -= snapshot.length;
			this.media.set(partName, { contentType: header.type, bytes: snapshot });
		}
		const image = {
			partName,
			relId: '',
			contentType: header.type,
			widthPx: header.width,
			heightPx: header.height,
		};
		this.seen.set(bytes, image);
		return image;
	}

	#size(image: InlineImage, width?: number, height?: number, alt?: string): InlineImage {
		const widthPx =
			width ?? (height === undefined ? image.widthPx : (height * image.widthPx) / image.heightPx);
		const heightPx = height ?? (widthPx * image.heightPx) / image.widthPx;
		if (![widthPx, heightPx].every((size) => size > 0 && size <= 8192))
			throw new RangeError('Invalid merge picture dimensions.');
		return { ...image, widthPx, heightPx, ...(alt !== undefined && { altText: alt }) };
	}

	picture(value: MergePicture): InlineImage {
		const image = value.bytes instanceof Uint8Array && this.#image(value.bytes);
		if (!image) throw new TypeError('Supply a supported PNG or JPEG for the merge picture.');
		return this.#size(image, value.widthPx, value.heightPx, value.altText);
	}

	html(attrs: ReadonlyMap<string, string>): InlineImage | undefined {
		const src = attrs.get('src');
		if (!src || !/^data:image\/(?:png|jpeg);base64,/i.test(src)) return;
		if (!this.inline.has(src)) {
			const picture = readSuppliedPicture(src);
			this.inline.set(src, picture && this.#image(picture.bytes));
		}
		const image = this.inline.get(src);
		return (
			image &&
			this.#size(
				image,
				dimension(attrs.get('width')),
				dimension(attrs.get('height')),
				attrs.get('alt'),
			)
		);
	}
}
