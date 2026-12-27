import type { VisioImage } from './model';
import type { VisioMetafileTreeConverter } from './convert-metafile';

/** Limits of one metafile kept as an SVG picture. The parsing worker's deadline bounds the whole document. */
export const VISIO_METAFILE_IMAGE_LIMITS = Object.freeze({
	maxInputBytes: 16 * 1024 * 1024,
	maxMarkup: 8 * 1024 * 1024,
	maxNodes: 200_000,
	maxDepth: 256,
	maxRecords: 500_000,
	maxDimension: 2048,
});

const ELEMENTS = new Set([
	'svg',
	'g',
	'defs',
	'path',
	'rect',
	'image',
	'text',
	'tspan',
	'clipPath',
	'mask',
	'pattern',
	'linearGradient',
	'radialGradient',
	'stop',
]);
/**
 * Gradients without an SVG counterpart are painted as pixels. At the own size of an icon, perhaps 20
 * pixels, they showed as blocks, so small metafiles are replayed up to four times larger. Large
 * ones are not: hairlines are one pixel wide at any size and would get thinner.
 */
function rasterScale(bytes: Uint8Array): number {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (view.getUint32(0, true) !== 1) return 1;
	const side = (at: number) => view.getInt32(at + 8, true) - view.getInt32(at, true) + 1;
	const longest = Math.max(side(8), side(12));
	// A whole number, as the converter rounds the size it draws at to whole pixels.
	return longest > 0 ? Math.min(4, Math.max(1, Math.floor(256 / longest))) : 1;
}
/** A frame this many times larger or smaller than the drawing is taken for a damaged header. */
const MAX_FRAME = 1000;
const NAME = /^(?!on)[a-z][\w-]*(?::[a-z]+)?$/iu;
const PICTURE = /^data:image\/(?:png|jpeg|gif|webp|bmp|svg\+xml);base64,[A-Za-z0-9+/=]*$/u;
const LOCAL = /^#[A-Za-z_][\w.-]{0,127}$/u;
const ESCAPES: Readonly<Record<string, string>> = {
	'&': '&amp;',
	'<': '&lt;',
	'>': '&gt;',
	'"': '&quot;',
};
/** XML text without the control characters a document may not contain. */
const escape = (value: string): string =>
	value
		// eslint-disable-next-line no-control-regex
		.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu, '\ufffd')
		.replace(/\p{Surrogate}/gu, '\ufffd')
		.replace(/[&<>"]/gu, (character) => ESCAPES[character]!);

interface TreeNode {
	tag?: unknown;
	attrs?: unknown;
	children?: unknown;
	text?: unknown;
}

/** Whether an attribute only describes the still picture: no handler, no address outside the file. */
const inert = (name: string, value: string): boolean =>
	NAME.test(name) &&
	(/href$/iu.test(name)
		? PICTURE.test(value) || LOCAL.test(value)
		: !/url\s*\((?!\s*#)|@import|image-set|\\/iu.test(value));

/** Markup of the converter's tree, or undefined when it holds anything but a still picture. */
function serialize(root: TreeNode): string | undefined {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	const parts: string[] = [];
	let nodes = 0,
		length = 0;
	const write = (text: string): boolean => {
		parts.push(text);
		return (length += text.length) <= limits.maxMarkup;
	};
	const visit = (node: TreeNode, depth: number): boolean => {
		if (++nodes > limits.maxNodes || depth > limits.maxDepth) return false;
		if (typeof node.tag !== 'string' || !ELEMENTS.has(node.tag)) return false;
		if ((node.tag === 'svg') !== !depth) return false;
		let start = `<${node.tag}`;
		for (const [name, raw] of Object.entries((node.attrs ?? {}) as Record<string, unknown>)) {
			const value = String(raw);
			if (!inert(name, value)) return false;
			start += ` ${name}="${escape(value)}"`;
		}
		if (!write(`${start}>`)) return false;
		if (typeof node.text === 'string' && !write(escape(node.text))) return false;
		if (Array.isArray(node.children))
			for (const child of node.children) if (!visit(child as TreeNode, depth + 1)) return false;
		return write(`</${node.tag}>`);
	};
	return visit(root, 0) ? parts.join('') : undefined;
}

/** What stands between `<` and `>`. The text and the attributes we write never contain either. */
const TAG = /^(\/?)([A-Za-z]+)((?: [\w:-]+="[^"<>]*")*)$/u;
const ATTRIBUTE = / ([\w:-]+)="([^"]*)"/gu;
const unescape = (value: string): string =>
	value.replace(
		/&(amp|lt|gt|quot);/gu,
		(_, name: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"' })[name]!,
	);

/** Check the bytes `convertMetafileToImage` wrote, after they crossed a worker or a host. */
export function inspectMetafileImage(
	bytes: Uint8Array,
): { pixelWidth: number; pixelHeight: number } | undefined {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	if (bytes.length > limits.maxMarkup) return undefined;
	const markup = new TextDecoder().decode(bytes);
	const open: string[] = [];
	const size: Record<string, number> = {};
	let nodes = 0;
	for (let at = 0; at < markup.length;) {
		if (markup[at] !== '<') {
			const next = markup.indexOf('<', at);
			const text = markup.slice(at, next < 0 ? undefined : next);
			if (!open.length || text.includes('>')) return undefined;
			at += text.length;
			continue;
		}
		const end = markup.indexOf('>', at);
		const token = end < 0 ? null : TAG.exec(markup.slice(at + 1, end));
		if (!token) return undefined;
		at = end + 1;
		const [, closing, tag, attributes] = token;
		if (closing) {
			if (attributes || open.pop() !== tag) return undefined;
			if (!open.length && at < markup.length) return undefined;
		} else {
			if (!ELEMENTS.has(tag!) || (tag === 'svg') !== !open.length) return undefined;
			if (++nodes > limits.maxNodes || open.length > limits.maxDepth) return undefined;
			for (const [, name, value] of attributes!.matchAll(ATTRIBUTE)) {
				if (!inert(name!, unescape(value!))) return undefined;
				if (tag === 'svg') size[name!] = Number(value);
			}
			open.push(tag!);
		}
	}
	const pixelWidth = Math.ceil(size.width ?? 0),
		pixelHeight = Math.ceil(size.height ?? 0);
	return !open.length && pixelWidth >= 1 && pixelHeight >= 1
		? { pixelWidth, pixelHeight }
		: undefined;
}

/** True for an enhanced metafile and for a Windows metafile, which Visio also stores as `.emf`. */
export function isMetafile(bytes: Uint8Array): boolean {
	if (bytes.length < 18) return false;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint32(0, true);
	if (start === 1 && bytes.length >= 88) return view.getUint32(40, true) === 0x464d4520;
	return start === 0x9ac6cdd7 || start === 0x00090001 || start === 0x00090002;
}

/**
 * The frame of an enhanced metafile relative to its bounds, as fractions of the bounds. The frame
 * is the picture including its empty margin, in 0.01 mm, and Windows stretches it to the size the
 * picture is shown at. The bounds, in device pixels, enclose only what is drawn; the converter's
 * output covers those.
 */
export function metafileFrame(
	bytes: Uint8Array,
): { x: number; y: number; width: number; height: number } | undefined {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (bytes.length < 88 || view.getUint32(0, true) !== 1) return undefined;
	const axis = (at: number, device: number) => {
		const from = view.getInt32(at, true),
			extent = view.getInt32(at + 8, true) - from + 1;
		const scale = view.getInt32(72 + device, true) / view.getInt32(80 + device, true) / 100;
		const start = view.getInt32(at + 16, true) * scale,
			end = view.getInt32(at + 24, true) * scale;
		return { from: (start - from) / extent, size: (end - start) / extent };
	};
	const x = axis(8, 0),
		y = axis(12, 4);
	const usable = ({ from, size }: typeof x) =>
		Math.abs(from) <= MAX_FRAME && size >= 1 / MAX_FRAME && size <= MAX_FRAME;
	return usable(x) && usable(y)
		? { x: x.from, y: y.from, width: x.size, height: y.size }
		: undefined;
}

/**
 * Replay a metafile into a self-contained SVG picture. Unlike `convertVisioMetafile`, which admits
 * a few drawing records as shapes of the scene, this takes text, bitmaps and EMF+ as well. The
 * result is only ever shown as an image, where a browser runs no script and loads nothing.
 */
export async function convertMetafileToImage(
	bytes: Uint8Array,
	converter: VisioMetafileTreeConverter,
	timeoutMs = 5000,
): Promise<VisioImage | undefined> {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	if (bytes.length > limits.maxInputBytes || !isMetafile(bytes)) return undefined;
	try {
		const tree = (await converter(bytes.slice().buffer, {
			dpiScale: rasterScale(bytes),
			maxWidth: limits.maxDimension,
			maxHeight: limits.maxDimension,
			maxCanvasDimension: limits.maxDimension,
			maxRecords: limits.maxRecords,
			timeoutMs,
			includeSize: true,
			idPrefix: 'visio-metafile-',
		})) as TreeNode | null;
		if (tree?.tag !== 'svg') return undefined;
		const attrs = (tree.attrs ?? {}) as Record<string, unknown>;
		let width = Number(attrs.width),
			height = Number(attrs.height);
		const frame = metafileFrame(bytes);
		if (frame) {
			attrs.viewBox = [
				frame.x * width,
				frame.y * height,
				(width *= frame.width),
				(height *= frame.height),
			].join(' ');
			const fit = Math.min(1, limits.maxDimension / Math.max(width, height));
			attrs.width = width = Math.max(1, width * fit);
			attrs.height = height = Math.max(1, height * fit);
			attrs.preserveAspectRatio = 'none';
		}
		const pixelWidth = Math.ceil(width),
			pixelHeight = Math.ceil(height);
		if (!(pixelWidth >= 1 && pixelHeight >= 1)) return undefined;
		if (Math.max(pixelWidth, pixelHeight) > limits.maxDimension) return undefined;
		const markup = serialize(tree);
		if (!markup) return undefined;
		const picture = new TextEncoder().encode(markup);
		if (picture.length > limits.maxMarkup) return undefined;
		return {
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/x-emf',
			pixelWidth,
			pixelHeight,
			bytes: picture,
		};
	} catch {
		// Unreadable, over budget or out of time.
		return undefined;
	}
}
