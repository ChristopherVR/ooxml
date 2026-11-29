// A small, fast reader for large, plain XML fragments (a worksheet's `<sheetData>`): it builds
// lightweight elements that answer the read-only subset of the DOM the readers use
// (`localName`, `namespaceURI`, `childNodes`, `textContent`, `getAttribute`, `hasAttribute`), so
// the same reading code runs over them. It decodes text and attributes the way the DOM parser
// does (line endings, attribute whitespace, the predefined and numeric entity references).
// Element prefixes resolve through the namespaces in scope where the fragment sits. Comments are
// skipped and CDATA sections kept as text, as the DOM's `textContent` reads them. Anything it does
// not handle (namespace declarations inside the fragment, an undeclared prefix, processing
// instructions, a comment XML forbids, unknown entities, malformed markup) makes it return
// `undefined` (the streaming form throws a `LiteDeclinedError`), and the caller parses the XML
// with the full parser instead.
import type { XmlElement } from './xml';

/** A text node is kept as its decoded string; elements are {@link LiteElement}s. */
export type LiteNode = LiteElement | string;

export class LiteElement {
	readonly nodeType = 1;
	readonly childNodes: LiteNode[] = [];
	/** Attribute names and values, alternating (elements carry few attributes). */
	readonly attrs: string[] = [];

	constructor(
		readonly tagName: string,
		readonly localName: string,
		readonly namespaceURI: string | null,
	) {}

	get nodeName(): string {
		return this.tagName;
	}

	get textContent(): string {
		const nodes = this.childNodes;
		if (nodes.length === 1 && typeof nodes[0] === 'string') return nodes[0];
		let out = '';
		for (const node of nodes) out += typeof node === 'string' ? node : node.textContent;
		return out;
	}

	getAttribute(name: string): string | null {
		const attrs = this.attrs;
		for (let i = 0; i < attrs.length; i += 2) if (attrs[i] === name) return attrs[i + 1] ?? null;
		return null;
	}

	hasAttribute(name: string): boolean {
		return this.getAttribute(name) !== null;
	}

	/** Only un-namespaced attributes are known by namespace (no declarations are read). */
	getAttributeNS(ns: string | null, local: string): string | null {
		return ns ? null : this.getAttribute(local);
	}

	/** This element typed as a DOM element for readers written against the DOM subset above. */
	asElement(): XmlElement {
		return this as unknown as XmlElement;
	}
}

const ENTITIES: ReadonlyMap<string, string> = new Map([
	['amp', '&'],
	['lt', '<'],
	['gt', '>'],
	['quot', '"'],
	['apos', "'"],
]);
const REFERENCE = /&(?:(?:#x([0-9A-Fa-f]+)|#([0-9]+)|([A-Za-z]+));)?/g;
const LINE_ENDS = /[\r\u0085\u2028\u2029]/;
const ATTR_SPACE = /[\t\n\r]/;
const ATTR_SPACE_G = /[\t\n\r]/g;

/** Decodes entity references; undefined when an `&` is not a known, well-formed reference. */
function decode(text: string): string | undefined {
	if (!text.includes('&')) return text;
	let ok = true;
	const out = text.replace(
		REFERENCE,
		(all, hex: string | undefined, dec: string | undefined, name: string | undefined) => {
			if (name !== undefined) {
				const value = ENTITIES.get(name);
				if (value === undefined) ok = false;
				return value ?? all;
			}
			if (hex !== undefined || dec !== undefined) {
				const code = hex !== undefined ? Number.parseInt(hex, 16) : Number(dec);
				if (!(code > 0 && code <= 0x10ffff)) {
					ok = false;
					return all;
				}
				return String.fromCodePoint(code);
			}
			ok = false;
			return all;
		},
	);
	return ok ? out : undefined;
}

const isSpace = (code: number): boolean => code === 32 || code === 9 || code === 10 || code === 13;

/** Namespaces in scope by prefix (`''` is the default namespace). */
export type LiteNamespaces = Readonly<Record<string, string>>;

/**
 * Thrown while iterating {@link liteChildElements} at markup this reader does not handle, where
 * {@link parseLiteFragment} returns undefined: the caller reads the XML with the full parser.
 */
export class LiteDeclinedError extends Error {
	constructor() {
		super('The XML fragment needs the full parser');
		this.name = 'LiteDeclinedError';
	}
}

/**
 * Parses the content of one element (its children) into the container {@link LiteElement}
 * `container`, resolving element prefixes through `namespaces`. Returns undefined when the
 * fragment uses markup this reader does not handle or is malformed.
 */
export function parseLiteFragment(
	xml: string,
	container: LiteElement,
	namespaces: LiteNamespaces,
): LiteElement | undefined {
	const nsMap = new Map(Object.entries(namespaces));
	const source = LINE_ENDS.test(xml)
		? xml.replace(/\r[\n\u0085]/g, '\n').replace(/[\r\u0085\u2028\u2029]/g, '\n')
		: xml;
	const stack: LiteElement[] = [container];
	let top = container;
	const n = source.length;
	let pos = 0;
	while (pos < n) {
		const lt = source.indexOf('<', pos);
		const end = lt < 0 ? n : lt;
		if (end > pos) {
			const text = decode(source.slice(pos, end));
			if (text === undefined) return undefined;
			top.childNodes.push(text);
		}
		if (lt < 0) break;
		const next = source.charCodeAt(lt + 1);
		if (next === 33) {
			const after = skipCommentOrCdata(source, lt, top);
			if (after < 0) return undefined;
			pos = after;
			continue;
		}
		if (next === 47) {
			const gt = source.indexOf('>', lt);
			if (gt < 0 || stack.length < 2 || !matchesCloseTag(source, lt + 2, gt, top.tagName))
				return undefined;
			stack.pop();
			top = stack[stack.length - 1] as LiteElement;
			pos = gt + 1;
			continue;
		}
		const afterTag = readStartTag(source, lt + 1, nsMap, top, stack);
		if (afterTag < 0) return undefined;
		top = stack[stack.length - 1] as LiteElement;
		pos = afterTag;
	}
	return stack.length === 1 ? container : undefined;
}

/**
 * The child elements of a fragment, read as {@link parseLiteFragment} reads them but built one at
 * a time: each is complete when it is yielded and the next is read only when asked for, so a
 * large fragment (the rows of a worksheet) never exists as one tree. Where `parseLiteFragment`
 * returns undefined, the iteration throws a {@link LiteDeclinedError}, possibly after some
 * elements have been yielded.
 */
export function* liteChildElements(
	xml: string,
	namespaces: LiteNamespaces,
): Generator<XmlElement, void, undefined> {
	const nsMap = new Map(Object.entries(namespaces));
	const source = LINE_ENDS.test(xml)
		? xml.replace(/\r[\n\u0085]/g, '\n').replace(/[\r\u0085\u2028\u2029]/g, '\n')
		: xml;
	const root = new LiteElement('', '', null);
	const level = root.childNodes;
	const stack: LiteElement[] = [root];
	let top = root;
	const n = source.length;
	let pos = 0;
	while (pos < n) {
		if (level.length && stack.length === 1) {
			for (let idx = 0; idx < level.length; idx++) {
				const item = level[idx];
				if (item && typeof item !== 'string') yield item.asElement();
			}
			level.length = 0;
		}
		const lt = source.indexOf('<', pos);
		const end = lt < 0 ? n : lt;
		if (end > pos) {
			const text = decode(source.slice(pos, end));
			if (text === undefined) throw new LiteDeclinedError();
			top.childNodes.push(text);
		}
		if (lt < 0) break;
		const next = source.charCodeAt(lt + 1);
		if (next === 33) {
			const after = skipCommentOrCdata(source, lt, top);
			if (after < 0) throw new LiteDeclinedError();
			pos = after;
			continue;
		}
		if (next === 47) {
			const gt = source.indexOf('>', lt);
			if (gt < 0 || stack.length < 2 || !matchesCloseTag(source, lt + 2, gt, top.tagName))
				throw new LiteDeclinedError();
			stack.pop();
			top = stack[stack.length - 1] as LiteElement;
			pos = gt + 1;
			continue;
		}
		const afterTag = readStartTag(source, lt + 1, nsMap, top, stack);
		if (afterTag < 0) throw new LiteDeclinedError();
		top = stack[stack.length - 1] as LiteElement;
		pos = afterTag;
	}
	if (stack.length !== 1) throw new LiteDeclinedError();
	for (let idx = 0; idx < level.length; idx++) {
		const item = level[idx];
		if (item && typeof item !== 'string') yield item.asElement();
	}
}

function matchesCloseTag(source: string, start: number, gt: number, tagName: string): boolean {
	let end = gt;
	while (end > start && isSpace(source.charCodeAt(end - 1))) end--;
	const len = end - start;
	if (len !== tagName.length) return false;
	for (let i = 0; i < len; i++) {
		if (source.charCodeAt(start + i) !== tagName.charCodeAt(i)) return false;
	}
	return true;
}

/** `parseXml` refuses a part holding these anywhere, even quoted in a comment or CDATA. */
const DECLARATIONS = /<!DOCTYPE|<!ENTITY/i;

/**
 * Reads the comment or CDATA section at `lt` (a `<!`), adding CDATA text to `parent`, and returns
 * the position after it; -1 for other `<!` markup, an unterminated section, a comment with `--`
 * inside or a `-` before its end, which XML forbids, or a section quoting a declaration (the full
 * parser then decides).
 */
function skipCommentOrCdata(source: string, lt: number, parent: LiteElement): number {
	if (source.startsWith('<!--', lt)) {
		const end = source.indexOf('-->', lt + 4);
		if (end < 0) return -1;
		const body = source.slice(lt + 4, end);
		if (body.includes('--') || body.endsWith('-') || DECLARATIONS.test(body)) return -1;
		return end + 3;
	}
	if (source.startsWith('<![CDATA[', lt)) {
		const end = source.indexOf(']]>', lt + 9);
		if (end < 0) return -1;
		const text = source.slice(lt + 9, end);
		if (DECLARATIONS.test(text)) return -1;
		parent.childNodes.push(text);
		return end + 3;
	}
	return -1;
}

/** Reads a start tag from just after its `<`, appending it to `parent` (and `stack` if not self-closing). Returns next index, or -1 if declined. */
function readStartTag(
	source: string,
	from: number,
	namespaces: ReadonlyMap<string, string>,
	parent: LiteElement,
	stack: LiteElement[],
): number {
	const n = source.length;
	let i = from;
	let colon = -1;
	while (i < n) {
		const code = source.charCodeAt(i);
		if (isSpace(code) || code === 62 || code === 47) break;
		if (code === 58) {
			if (colon >= 0) return -1;
			colon = i;
		} else if (code === 60 || code === 33 || code === 63) return -1;
		i++;
	}
	if (i === from || colon === from || colon === i - 1) return -1;
	const tagName = source.slice(from, i);
	const prefix = colon < 0 ? '' : source.slice(from, colon);
	const ns = namespaces.get(prefix);
	if (ns === undefined && prefix) return -1;
	const element = new LiteElement(
		tagName,
		colon < 0 ? tagName : source.slice(colon + 1, i),
		ns || null,
	);
	const attrs = element.attrs;
	for (;;) {
		while (i < n && isSpace(source.charCodeAt(i))) i++;
		if (i >= n) return -1;
		const code = source.charCodeAt(i);
		if (code === 62) {
			parent.childNodes.push(element);
			stack.push(element);
			return i + 1;
		}
		if (code === 47) {
			if (source.charCodeAt(i + 1) !== 62) return -1;
			parent.childNodes.push(element);
			return i + 2;
		}
		// Scan attribute name directly up to space or '='.
		const nameStart = i;
		let attrColon = -1;
		while (i < n) {
			const ac = source.charCodeAt(i);
			if (ac === 61 || isSpace(ac)) break;
			if (ac === 60 || ac === 62 || ac === 47 || ac === 34 || ac === 39) return -1;
			if (ac === 58 && attrColon < 0) attrColon = i;
			i++;
		}
		const nameEnd = i;
		if (nameEnd === nameStart) return -1;
		while (i < n && isSpace(source.charCodeAt(i))) i++;
		if (source.charCodeAt(i) !== 61) return -1;
		const name = source.slice(nameStart, nameEnd);
		if (name.charCodeAt(0) === 120 && name.startsWith('xmlns')) return -1;
		// The DOM parser rejects an attribute prefix that is not declared (`xml` always is).
		if (attrColon >= 0) {
			const attrPrefix = source.slice(nameStart, attrColon);
			if (attrPrefix && attrPrefix !== 'xml' && !namespaces.get(attrPrefix)) return -1;
		}
		let q = i + 1;
		while (q < n && isSpace(source.charCodeAt(q))) q++;
		const quoteCode = source.charCodeAt(q);
		if (quoteCode !== 34 && quoteCode !== 39) return -1;
		const close = source.indexOf(quoteCode === 34 ? '"' : "'", q + 1);
		if (close < 0) return -1;
		const raw = source.slice(q + 1, close);
		if (raw.includes('<')) return -1;
		for (let k = 0; k < attrs.length; k += 2) {
			if (attrs[k] === name) return -1;
		}
		const normalized = ATTR_SPACE.test(raw) ? raw.replace(ATTR_SPACE_G, ' ') : raw;
		const value = decode(normalized);
		if (value === undefined) return -1;
		attrs.push(name, value);
		i = close + 1;
		const after = source.charCodeAt(i);
		if (i < n && !isSpace(after) && after !== 62 && after !== 47) return -1;
	}
}
