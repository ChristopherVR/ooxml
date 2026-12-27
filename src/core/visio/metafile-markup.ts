// The SVG form of a metafile: written here, and checked again before it is shown.
import { MetafilePixels } from './metafile-pixels';

/** Limits of one metafile kept as an SVG picture. The parsing worker's deadline bounds the whole document. */
export const VISIO_METAFILE_IMAGE_LIMITS = Object.freeze({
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
const NAME = /^(?!on)[a-z][a-z\d-]*$/iu;
/** The only names with a prefix or a namespace, each with the one value it may have. */
const NAMESPACED: Readonly<Record<string, string>> = {
	xmlns: 'http://www.w3.org/2000/svg',
	'xmlns:xlink': 'http://www.w3.org/1999/xlink',
	'xml:space': 'preserve',
};
/** Pixels only: the converter puts no SVG inside its SVG. */
const PICTURE = /^data:image\/(?:png|jpeg|gif|webp|bmp);base64,[A-Za-z0-9+/=]*$/u;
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

export interface TreeNode {
	tag?: unknown;
	attrs?: unknown;
	children?: unknown;
	text?: unknown;
}

/** Whether an attribute only describes the still picture: no handler, no address outside the file. */
const inert = (name: string, value: string): boolean =>
	Object.hasOwn(NAMESPACED, name)
		? NAMESPACED[name] === value
		: NAME.test(name) &&
			(/href$/iu.test(name)
				? PICTURE.test(value) || LOCAL.test(value)
				: !/url\s*\((?!\s*#)|\bsrc\s*\(|@import|image-set|\\/iu.test(value));

/** Why there is no markup: too large, too many pixels, or more than a still picture. */
type MarkupFailure = 'output' | 'pixels' | 'content';

/** Markup of the converter's tree, with the pixels of the pictures in it, or why there is none. */
export function metafileMarkup(
	root: TreeNode,
): { markup: string; pixels: number } | { failure: MarkupFailure } {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	const parts: string[] = [];
	let nodes = 0,
		length = 0,
		failure: MarkupFailure = 'output';
	const pictures = new MetafilePixels();
	const refuse = (reason: MarkupFailure = 'content'): false => {
		failure = reason;
		return false;
	};
	const write = (text: string): boolean => {
		parts.push(text);
		return (length += text.length) <= limits.maxMarkup;
	};
	const visit = (node: TreeNode, depth: number): boolean => {
		if (++nodes > limits.maxNodes || depth > limits.maxDepth) return false;
		if (typeof node.tag !== 'string' || !ELEMENTS.has(node.tag)) return refuse();
		if ((node.tag === 'svg') !== !depth) return refuse();
		let start = `<${node.tag}`;
		for (const [name, raw] of Object.entries((node.attrs ?? {}) as Record<string, unknown>)) {
			const value = String(raw);
			if (!inert(name, value)) return refuse();
			if (!pictures.add(value)) return refuse('pixels');
			start += ` ${name}="${escape(value)}"`;
		}
		if (!write(`${start}>`)) return false;
		if (typeof node.text === 'string' && !write(escape(node.text))) return false;
		if (Array.isArray(node.children))
			for (const child of node.children) if (!visit(child as TreeNode, depth + 1)) return false;
		return write(`</${node.tag}>`);
	};
	return visit(root, 0) ? { markup: parts.join(''), pixels: pictures.total } : { failure };
}

/** What stands between `<` and `>`. The text and the attributes we write never contain either. */
const TAG = /^(\/?)([A-Za-z]+)((?: [\w:-]+="[^"<>]*")*)$/u;
const ATTRIBUTE = / ([\w:-]+)="([^"]*)"/gu;
/** An ampersand that starts anything but the four entities we write. */
const ENTITY = /&(?!(?:amp|lt|gt|quot);)/u;
const unescape = (value: string): string =>
	value.replace(
		/&(amp|lt|gt|quot);/gu,
		(_, name: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"' })[name]!,
	);

/** Check the bytes `metafileMarkup` wrote, after they crossed a worker or a host. */
export function inspectMetafileImage(
	bytes: Uint8Array,
): { pixelWidth: number; pixelHeight: number; pixels: number } | undefined {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	if (bytes.length > limits.maxMarkup) return undefined;
	const markup = new TextDecoder().decode(bytes);
	const open: string[] = [];
	const size: Record<string, number> = {};
	const pictures = new MetafilePixels();
	let nodes = 0;
	for (let at = 0; at < markup.length;) {
		if (markup[at] !== '<') {
			const next = markup.indexOf('<', at);
			const text = markup.slice(at, next < 0 ? undefined : next);
			if (!open.length || text.includes('>') || ENTITY.test(text)) return undefined;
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
				if (ENTITY.test(value!) || !inert(name!, unescape(value!))) return undefined;
				if (!pictures.add(value!)) return undefined;
				if (tag === 'svg') size[name!] = Number(value);
			}
			open.push(tag!);
		}
	}
	const pixelWidth = Math.ceil(size.width ?? 0),
		pixelHeight = Math.ceil(size.height ?? 0);
	return !open.length && pixelWidth >= 1 && pixelHeight >= 1
		? { pixelWidth, pixelHeight, pixels: pictures.total }
		: undefined;
}
