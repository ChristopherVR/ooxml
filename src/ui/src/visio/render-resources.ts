import { pictureUrl } from 'ooxml-core/opc';
import type { VisioImage, VisioStyle } from 'ooxml-core/visio';
import { shadowHatch } from 'ooxml-core/visio/ui';
import { picturePainter } from './picture-filter';
import type { FilterHold } from './picture-filter-store';
import { svgElement, uniqueId } from './render-svg';

const MAX_EMBEDDED_BYTES = 16 * 1024 * 1024;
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
	imageUrl(image: VisioImage): string {
		if (this.disposed) throw new Error('Render resources have been disposed.');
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
				url = pictureUrl(image.bytes, image.mimeType);
			}
			types.set(image.mimeType, url);
		}
		return url;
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
