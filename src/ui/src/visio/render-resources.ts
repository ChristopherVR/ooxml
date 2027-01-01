import { pictureUrl } from 'ooxml-core/opc';
import type { VisioImage, VisioStyle } from 'ooxml-core/visio';
import { PICTURE_LINE_WIDTH, shadowHatch, widenPictureLines } from 'ooxml-core/visio/ui';
import { picturePainter } from './picture-filter';
import type { FilterHold } from './picture-filter-store';
import { svgElement, uniqueId } from './render-svg';

const MAX_EMBEDDED_BYTES = 16 * 1024 * 1024;
/** The copies of metafiles with wider lines on a page. Past either limit a metafile is shown as it is. */
export const MAX_WIDENED_PICTURES = 100;
const MAX_WIDENED_BYTES = 8 * 1024 * 1024;
/** The `data:` URLs of these copies, as long as the core keeps a copy for the next time. */
const widenedUrls = new WeakMap<Uint8Array, string>();
/** One reference per shared core image resource, with explicit per-render disposal. */
export class RenderResources {
	#images = new Map<Uint8Array, Map<string, string>>();
	#bevels = new Map<string, string>();
	#markers = new Map<string, string>();
	#gradients = new Map<string, string>();
	#hatches = new Map<string, ReturnType<typeof shadowHatch>>();
	disposed = false;
	#embeddedBytes = 0;
	/** Pictures drawn without their blur, sharpening or noise reduction, and the nodes showing them. */
	readonly unpainted: [VisioImage, SVGElement][] = [];
	/** What a page on screen holds of the filtered pictures. */
	readonly hold?: FilterHold;
	constructor(
		private readonly definitions?: SVGDefsElement,
		live = false,
	) {
		if (live) this.hold = { works: new Set(), pixels: 0 };
	}
	get portable(): boolean {
		return !!this.definitions;
	}
	/** Deduplicate identical `<marker>` definitions within a single page render pass. */
	cachedMarker(key: string): string | undefined {
		return this.#markers.get(key);
	}
	rememberMarker(key: string, id: string): void {
		this.#markers.set(key, id);
	}
	/** Deduplicate identical gradients and their sampled stop lists within a single page render pass. */
	cachedGradient(key: string): string | undefined {
		return this.#gradients.get(key);
	}
	rememberGradient(key: string, paintUrl: string): void {
		this.#gradients.set(key, paintUrl);
	}
	/** The hatch of a shadow, made once for all shadows that have the same one. */
	shadowHatch(style: VisioStyle, color: string): ReturnType<typeof shadowHatch> {
		if (!style.fillPattern) return undefined;
		const { fillPatternIndex, fillForegroundOpacity, fillBackgroundOpacity } = style;
		const key = [fillPatternIndex, color, fillForegroundOpacity, fillBackgroundOpacity].join('|');
		if (!this.#hatches.has(key)) this.#hatches.set(key, shadowHatch(style, color));
		return this.#hatches.get(key);
	}
	/** The least width of a line in a metafile, in inches (`RenderOptions.pictureLineWidth`). */
	pictureLineWidth = PICTURE_LINE_WIDTH;
	/** `width` and `height` are the inches it is shown at, where that decides how it is drawn. */
	imageUrl(image: VisioImage, width = 0, height = 0): string {
		if (this.disposed) throw new Error('Render resources have been disposed.');
		const { bytes } = image;
		image = this.#visibleLines(image, width, height);
		let types = this.#images.get(image.bytes);
		if (!types) {
			types = new Map();
			this.#images.set(image.bytes, types);
		}
		let url = types.get(image.mimeType);
		if (!url) {
			if (this.definitions) {
				// Check before base64 allocation. Shared byte arrays are encoded only once.
				const size = 4 * Math.ceil(image.bytes.byteLength / 3);
				url = this.#embed(size, () => `data:${image.mimeType};base64,${base64(image.bytes)}`);
			} else {
				// An SVG picture gets an opaque-origin data: URL, so opening it in a tab runs nothing here.
				url = widenedUrls.get(image.bytes) ?? pictureUrl(image.bytes, image.mimeType);
				if (image.bytes !== bytes) widenedUrls.set(image.bytes, url);
			}
			types.set(image.mimeType, url);
		}
		return url;
	}
	#widened = new Map<Uint8Array, Map<number, VisioImage>>();
	#copies = { count: 0, bytes: 0 };
	/** Told when a metafile got wider lines. */
	onWidened?: () => void;
	/** A metafile with its thinnest lines made wide enough to see, within the limits. Equal sizes share it. */
	#visibleLines(image: VisioImage, width: number, height: number): VisioImage {
		if (image.sourceMimeType !== 'image/x-emf' || image.mimeType !== 'image/svg+xml') return image;
		const scale = Math.sqrt((width / image.pixelWidth) * (height / image.pixelHeight));
		// Two digits are enough for a width, and let pictures of nearly one size be the same.
		const least = Number((this.pictureLineWidth / scale).toPrecision(2));
		if (!(least > 0 && least < Infinity)) return image;
		const sizes = this.#widened.get(image.bytes) ?? new Map<number, VisioImage>();
		this.#widened.set(image.bytes, sizes);
		let wide = sizes.get(least);
		if (!wide) {
			const { count, bytes: used } = this.#copies;
			const room = count < MAX_WIDENED_PICTURES && used + image.bytes.length <= MAX_WIDENED_BYTES;
			const bytes = room ? widenPictureLines(image.bytes, least) : image.bytes;
			if (bytes !== image.bytes) {
				this.#copies = { count: count + 1, bytes: used + bytes.length };
				this.onWidened?.();
			}
			sizes.set(least, (wide = bytes === image.bytes ? image : { ...image, bytes }));
		}
		return wide.bytes === image.bytes ? image : { ...image, bytes: wide.bytes };
	}
	/** An exported page can use the same shaded surface many times. */
	bevelUrl(href: string): string {
		let url = this.#bevels.get(href);
		if (!url) {
			url = this.#embed(href.length, () => href);
			this.#bevels.set(href, url);
		}
		return url;
	}
	#embed(size: number, source: () => string): string {
		if (!this.definitions || this.#embeddedBytes + size > MAX_EMBEDDED_BYTES)
			throw new Error('Embedded raster resources exceed the safe SVG export limit.');
		this.#embeddedBytes += size;
		const symbol = svgElement('symbol');
		symbol.id = uniqueId('visio-export-image');
		symbol.setAttribute('viewBox', '0 0 1 1');
		symbol.setAttribute('preserveAspectRatio', 'none');
		const node = svgElement('image');
		node.setAttribute('width', '1');
		node.setAttribute('height', '1');
		node.setAttribute('preserveAspectRatio', 'none');
		node.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', source());
		symbol.append(node);
		this.definitions.append(symbol);
		return `#${symbol.id}`;
	}
	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		if (this.hold) picturePainter()?.dropFiltered(this.hold);
		if (!this.portable)
			for (const types of this.#images.values())
				for (const url of types.values()) URL.revokeObjectURL(url);
		this.#images.clear();
		this.#widened.clear();
		this.#bevels.clear();
		this.#markers.clear();
		this.#gradients.clear();
		this.#hatches.clear();
	}
}

function base64(bytes: Uint8Array): string {
	const chunks: string[] = [];
	// A multiple of three keeps all but the last chunk free of base64 padding.
	for (let offset = 0; offset < bytes.length; offset += 24_576)
		chunks.push(btoa(String.fromCharCode(...bytes.subarray(offset, offset + 24_576))));
	return chunks.join('');
}
