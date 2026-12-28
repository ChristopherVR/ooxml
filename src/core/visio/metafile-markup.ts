// The SVG form of a metafile: written here, and checked again before it is shown.
import { MetafilePixels } from './metafile-pixels';

/** Limits of one metafile kept as an SVG picture. The parsing worker's deadline bounds the whole document. */
export const VISIO_METAFILE_IMAGE_LIMITS = Object.freeze({
	maxMarkup: 8 * 1024 * 1024,
	maxNodes: 200_000,
	maxDepth: 256,
	/** Metafiles inside each other, as deep as the converter draws them. */
	maxNesting: 3,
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
const PICTURE = /^data:image\/(?:png|jpeg|gif|webp|bmp);base64,[A-Za-z0-9+/=]*$/u;
/** A Windows metafile inside the metafile, which the converter writes as an SVG picture of its own. */
const NESTED = /^data:image\/svg\+xml;base64,([A-Za-z0-9+/=]*)$/u;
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

/** What a picture and the metafiles inside it hold together. */
interface Contents {
	nodes: number;
	pictures: MetafilePixels;
}

/** Why an attribute may not be there, if so. An SVG picture has to pass the check of its own. */
function attributeFailure(
	tag: string,
	name: string,
	value: string,
	contents: Contents,
	nesting: number,
): MarkupFailure | undefined {
	const nested = tag === 'image' && name === 'href' ? NESTED.exec(value) : null;
	if (nested) {
		if (nesting >= VISIO_METAFILE_IMAGE_LIMITS.maxNesting) return 'content';
		const read = readMarkup(decode(nested[1]!), contents, nesting + 1);
		return 'failure' in read ? read.failure : undefined;
	}
	if (!inert(name, value)) return 'content';
	return contents.pictures.add(value) ? undefined : 'pixels';
}

/** Markup of the converter's tree, with the pixels of the pictures in it, or why there is none. */
export function metafileMarkup(
	root: TreeNode,
): { markup: string; pixels: number } | { failure: MarkupFailure } {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	const parts: string[] = [];
	const contents: Contents = { nodes: 0, pictures: new MetafilePixels() };
	let length = 0,
		failure: MarkupFailure = 'output';
	const refuse = (reason: MarkupFailure = 'content'): false => {
		failure = reason;
		return false;
	};
	const write = (text: string): boolean => {
		parts.push(text);
		return (length += text.length) <= limits.maxMarkup;
	};
	const visit = (node: TreeNode, depth: number): boolean => {
		if (++contents.nodes > limits.maxNodes || depth > limits.maxDepth) return false;
		if (typeof node.tag !== 'string' || !ELEMENTS.has(node.tag)) return refuse();
		if ((node.tag === 'svg') !== !depth) return refuse();
		let start = `<${node.tag}`;
		for (const [name, raw] of Object.entries((node.attrs ?? {}) as Record<string, unknown>)) {
			const value = String(raw);
			const reason = attributeFailure(node.tag, name, value, contents, 0);
			if (reason) return refuse(reason);
			start += ` ${name}="${escape(value)}"`;
		}
		if (!write(`${start}>`)) return false;
		if (typeof node.text === 'string' && !write(escape(node.text))) return false;
		if (Array.isArray(node.children))
			for (const child of node.children) if (!visit(child as TreeNode, depth + 1)) return false;
		return write(`</${node.tag}>`);
	};
	return visit(root, 0) ? { markup: parts.join(''), pixels: contents.pictures.total } : { failure };
}

/** What stands between `<` and `>`. The text and the attributes never contain either. */
const TAG = /^(\/?)([A-Za-z]+)((?: [\w:-]+="[^"<>]*")*)(\/?)$/u;
const ATTRIBUTE = / ([\w:-]+)="([^"]*)"/gu;
/** An ampersand that starts anything but the four entities we write. */
const ENTITY = /&(?!(?:amp|lt|gt|quot);)/u;
const unescape = (value: string): string =>
	value.replace(
		/&(amp|lt|gt|quot);/gu,
		(_, name: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"' })[name]!,
	);

/** The markup in a base64 address, or nothing, which is no picture. */
function decode(base64: string): string {
	try {
		return new TextDecoder().decode(Uint8Array.from(atob(base64), (byte) => byte.charCodeAt(0)));
	} catch {
		return '';
	}
}

/** Check markup by the rules `metafileMarkup` writes it, and add what it holds to `contents`. */
function readMarkup(
	markup: string,
	contents: Contents,
	nesting: number,
): { pixelWidth: number; pixelHeight: number } | { failure: MarkupFailure } {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	const refused = { failure: 'content' } as const;
	const open: string[] = [];
	const size: Record<string, number> = {};
	for (let at = 0; at < markup.length;) {
		if (markup[at] !== '<') {
			const next = markup.indexOf('<', at);
			const text = markup.slice(at, next < 0 ? undefined : next);
			if (!open.length || text.includes('>') || ENTITY.test(text)) return refused;
			at += text.length;
			continue;
		}
		const end = markup.indexOf('>', at);
		const token = end < 0 ? null : TAG.exec(markup.slice(at + 1, end));
		if (!token) return refused;
		at = end + 1;
		const [, closing, tag, attributes, empty] = token;
		if (closing) {
			if (attributes || empty || open.pop() !== tag) return refused;
		} else {
			if (!ELEMENTS.has(tag!) || (tag === 'svg') !== !open.length) return refused;
			if (++contents.nodes > limits.maxNodes || open.length > limits.maxDepth)
				return { failure: 'output' };
			for (const [, name, value] of attributes!.matchAll(ATTRIBUTE)) {
				if (ENTITY.test(value!)) return refused;
				const failure = attributeFailure(tag!, name!, unescape(value!), contents, nesting);
				if (failure) return { failure };
				if (tag === 'svg') size[name!] = Number(value);
			}
			if (!empty) open.push(tag!);
		}
		if (!open.length && at < markup.length) return refused;
	}
	const pixelWidth = Math.ceil(size.width ?? 0),
		pixelHeight = Math.ceil(size.height ?? 0);
	return !open.length && pixelWidth >= 1 && pixelHeight >= 1
		? { pixelWidth, pixelHeight }
		: refused;
}

/** Check the bytes `metafileMarkup` wrote, after they crossed a worker or a host. */
export function inspectMetafileImage(
	bytes: Uint8Array,
): { pixelWidth: number; pixelHeight: number; pixels: number } | undefined {
	if (bytes.length > VISIO_METAFILE_IMAGE_LIMITS.maxMarkup) return undefined;
	const contents: Contents = { nodes: 0, pictures: new MetafilePixels() };
	const read = readMarkup(new TextDecoder().decode(bytes), contents, 0);
	return 'failure' in read ? undefined : { ...read, pixels: contents.pictures.total };
}
