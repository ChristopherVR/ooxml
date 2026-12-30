// Lightweight read-only DOM element and document representations shared by `lite.ts`,
// `lite-doc.ts`, and `xml.ts` (`buildXml`). Kept free of runtime imports from `xml.ts` so the
// module graph stays acyclic.
import type { XmlDocument, XmlElement } from './xml';

// Characters XML 1.0 cannot carry (`./xml-chars` re-exports these; they live here so every
// serializer shares the module it already loads). `\b`, `\v` and `\f` are U+0008, U+000B and
// U+000C; with the u flag a surrogate range matches only unpaired surrogates.

const NON_XML_RE = /[\0-\b\v\f\x0E-\x1F\uFFFE\uFFFF\uD800-\uDFFF]/u;
const NON_XML_RE_G = /[\0-\b\v\f\x0E-\x1F\uFFFE\uFFFF\uD800-\uDFFF]/gu;

/** `text` without the characters XML 1.0 cannot carry; what DrawingML text keeps of them. */
export const stripNonXml = (text: string): string =>
	NON_XML_RE.test(text) ? text.replace(NON_XML_RE_G, '') : text;

/** Whether `text` holds a character XML 1.0 cannot carry. */
export const hasNonXml = (text: string): boolean => NON_XML_RE.test(text);

/** XML 1.0 reserved `xml:` prefix namespace URI. */
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';
/** XML Namespaces 1.0 reserved `xmlns` namespace URI. */
export const XMLNS_NS = 'http://www.w3.org/2000/xmlns/';

/** DOM-compatible attribute descriptor exposed by {@link LiteElement.attributes}. */
export interface LiteAttr {
	readonly name: string;
	readonly localName: string;
	readonly prefix: string | null;
	readonly namespaceURI: string | null;
	readonly value: string;
}

/** DOM `NamedNodeMap`-compatible array of {@link LiteAttr}s supporting `.item()`, indexing, and iteration. */
export class LiteAttrList extends Array<LiteAttr> {
	item(index: number): LiteAttr | null {
		return this[index] ?? null;
	}

	getNamedItem(name: string): LiteAttr | null {
		return this.find((attr) => attr.name === name) ?? null;
	}

	getNamedItemNS(ns: string | null, localName: string): LiteAttr | null {
		return (
			this.find((attr) => attr.localName === localName && attr.namespaceURI === (ns || null)) ??
			null
		);
	}
}

const EMPTY_ATTRS: LiteAttrList = new LiteAttrList();

/** A text node is kept as its decoded string; elements are {@link LiteElement}s. */
export type LiteNode = LiteElement | string;

/**
 * Thrown at markup the lightweight parser declines to handle so the caller can fall back to the
 * full DOM parser (`parseXml`).
 */
export class LiteDeclinedError extends Error {
	constructor() {
		super('The XML input needs the full parser');
		this.name = 'LiteDeclinedError';
	}
}

export const isXmlSpace = (code: number): boolean =>
	code === 32 || code === 9 || code === 10 || code === 13;

// The chart and DrawingML readers can run in separate bundles. Recognise the
// same read-only node representation across them without adding a field to every node.
const liteKind = Symbol.for('ooxml-core.xml.liteNode.v1');
function isLiteKind(node: unknown, kind: 1 | 9): boolean {
	return typeof node === 'object' && node !== null && liteKind in node && node[liteKind] === kind;
}

type Matches = (element: LiteElement) => boolean;
const named =
	(ns: string | null, localName: string): Matches =>
	(element) =>
		(localName === '*' || element.localName === localName) &&
		(ns === '*' || element.namespaceURI === (ns || null));
const tagged =
	(tagName: string): Matches =>
	(element) =>
		tagName === '*' || element.tagName === tagName;

/** The elements among `nodes` and their descendants that match, in document order. */
function collect(
	nodes: readonly LiteNode[],
	matches: Matches,
	out: LiteElement[] = [],
): LiteElement[] {
	for (let i = 0; i < nodes.length; i++) {
		const node = nodes[i];
		if (!node || typeof node === 'string') continue;
		if (matches(node)) out.push(node);
		if (node.childNodes.length > 0) collect(node.childNodes, matches, out);
	}
	return out;
}

/**
 * A read-only DOM element. Its fields are described here because bundlers ship the comments inside a
 * class body:
 * - `attrs`: attribute names and values, alternating (elements carry few attributes).
 * - `sourceStart`, `sourceEnd`: the element's offsets in its source string (the end is exclusive),
 *   and `innerStart`, `innerEnd` those of its content, when `recordSpans` was set.
 * - `_ns` (internal): the namespaces in scope, shared with the parent when unchanged.
 * - `_source` (internal): the normalized source string, when `recordSpans` was set.
 * - `_siblingIndex` (internal): the index in `parentNode.childNodes` for O(1) `nextSibling` lookups,
 *   -1 when unset.
 * - `attributes`: the default namespace does not apply to those without a prefix (XML Namespaces
 *   1.0, section 6.2).
 * - `removeChild`: serialization reads `childNodes`, so the child leaves the output.
 * - `asElement`: the element typed for readers written against the read-only DOM subset.
 */
export class LiteElement {
	readonly nodeType = 1;
	get [liteKind]() {
		return this.nodeType;
	}
	static [Symbol.hasInstance](node: unknown): boolean {
		return isLiteKind(node, 1);
	}

	readonly prefix: string | null;
	parentNode: LiteElement | null = null;
	readonly childNodes: LiteNode[] = [];
	readonly attrs: string[];
	sourceStart?: number;
	sourceEnd?: number;
	innerStart?: number;
	innerEnd?: number;
	_ns?: ReadonlyMap<string, string>;
	_source?: string;
	_siblingIndex = -1;
	private _attrsCache?: LiteAttrList;

	constructor(
		readonly tagName: string,
		readonly localName: string,
		readonly namespaceURI: string | null,
		prefix?: string | null,
		attrs?: string[],
	) {
		this.attrs = attrs ?? [];
		this.prefix =
			prefix !== undefined
				? prefix
				: tagName.length > localName.length
					? tagName.slice(0, tagName.length - localName.length - 1)
					: null;
	}

	get nodeName(): string {
		return this.tagName;
	}

	lookupNamespaceURI(prefix: string | null): string | null {
		if (prefix === 'xml') return XML_NS;
		if (prefix === 'xmlns') return XMLNS_NS;
		return this._ns?.get(prefix ?? '') ?? null;
	}

	get firstChild(): LiteNode | null {
		return this.childNodes[0] ?? null;
	}

	get lastChild(): LiteNode | null {
		return this.childNodes.at(-1) ?? null;
	}

	removeChild<T extends LiteNode>(child: T): T {
		const index = this.childNodes.indexOf(child);
		if (index < 0) throw new Error('The node to be removed is not a child of this node.');
		this.childNodes.splice(index, 1);
		if (typeof child !== 'string') {
			child.parentNode = null;
			child._siblingIndex = -1;
		}
		return child;
	}

	get nextSibling(): LiteNode | null {
		const siblings = this.parentNode?.childNodes;
		if (!siblings) return null;
		const cached = this._siblingIndex;
		if (cached >= 0 && siblings[cached] === this) {
			return siblings[cached + 1] ?? null;
		}
		const index = siblings.indexOf(this);
		if (index >= 0) this._siblingIndex = index;
		return index >= 0 ? (siblings[index + 1] ?? null) : null;
	}

	get textContent(): string {
		const nodes = this.childNodes;
		if (nodes.length === 1 && typeof nodes[0] === 'string') return nodes[0];
		let out = '';
		for (let i = 0; i < nodes.length; i++) {
			const node = nodes[i];
			if (node !== undefined) out += typeof node === 'string' ? node : node.textContent;
		}
		return out;
	}

	get attributes(): LiteAttrList {
		if (this._attrsCache) return this._attrsCache;
		const attrs = this.attrs;
		if (attrs.length === 0) return EMPTY_ATTRS;
		const list = new LiteAttrList();
		for (let i = 0; i < attrs.length; i += 2) {
			const name = attrs[i]!;
			const value = attrs[i + 1]!;
			const colon = name.indexOf(':');
			const prefix = colon > 0 ? name.slice(0, colon) : null;
			list.push({
				name,
				localName: prefix ? name.slice(colon + 1) : name,
				prefix,
				namespaceURI: name === 'xmlns' ? XMLNS_NS : prefix ? this.lookupNamespaceURI(prefix) : null,
				value,
			});
		}
		this._attrsCache = list;
		return list;
	}

	getAttribute(name: string): string | null {
		const attrs = this.attrs;
		for (let i = 0; i < attrs.length; i += 2) if (attrs[i] === name) return attrs[i + 1] ?? null;
		return null;
	}

	hasAttribute(name: string): boolean {
		return this.getAttribute(name) !== null;
	}

	getAttributeNS(ns: string | null, local: string): string | null {
		const attrs = this.attrs;
		if (!ns) return local === 'xmlns' || local.includes(':') ? null : this.getAttribute(local);
		if (ns === XML_NS) return this.getAttribute(`xml:${local}`);
		if (ns === XMLNS_NS) return this.getAttribute(local === 'xmlns' ? local : `xmlns:${local}`);
		const nsMap = this._ns;
		if (!nsMap) return null;
		for (let i = 0; i < attrs.length; i += 2) {
			const name = attrs[i]!;
			const colon = name.indexOf(':');
			if (
				colon > 0 &&
				name.length - colon - 1 === local.length &&
				name.endsWith(local) &&
				nsMap.get(name.slice(0, colon)) === ns
			) {
				return attrs[i + 1] ?? null;
			}
		}
		return null;
	}

	hasAttributeNS(ns: string | null, local: string): boolean {
		return this.getAttributeNS(ns, local) !== null;
	}

	getElementsByTagNameNS(ns: string | null, localName: string): LiteElement[] {
		return collect(this.childNodes, named(ns, localName));
	}

	getElementsByTagName(tagName: string): LiteElement[] {
		return collect(this.childNodes, tagged(tagName));
	}

	asElement(): XmlElement {
		return this as unknown as XmlElement;
	}
}

export class LiteDocument {
	readonly nodeType = 9;
	get [liteKind]() {
		return this.nodeType;
	}
	static [Symbol.hasInstance](node: unknown): boolean {
		return isLiteKind(node, 9);
	}

	readonly childNodes: readonly LiteElement[];

	constructor(
		readonly documentElement: LiteElement,
		readonly source: string,
	) {
		this.childNodes = [documentElement];
	}

	getElementsByTagNameNS(ns: string | null, localName: string): LiteElement[] {
		return collect(this.childNodes, named(ns, localName));
	}

	getElementsByTagName(tagName: string): LiteElement[] {
		return collect(this.childNodes, tagged(tagName));
	}

	asDocument(): XmlDocument {
		return this as unknown as XmlDocument;
	}
}

/**
 * Slices the raw source XML for a {@link LiteElement} parsed with `recordSpans: true`.
 * Returns `undefined` when spans were not recorded or the element is not a `LiteElement`.
 */
export function sliceSourceXml(element: XmlElement, source?: string): string | undefined {
	return element instanceof LiteElement
		? span(element, element.sourceStart, element.sourceEnd, source)
		: undefined;
}

function span(element: LiteElement, start?: number, end?: number, source = element._source) {
	return start === undefined || end === undefined ? undefined : source?.slice(start, end);
}

/**
 * Slices the raw inner XML between an element's start and end tags when parsed with
 * `recordSpans: true`. Returns `undefined` if unavailable.
 */
export function sliceInnerSourceXml(element: XmlElement, source?: string): string | undefined {
	return element instanceof LiteElement
		? span(element, element.innerStart, element.innerEnd, source)
		: undefined;
}

const ESC_TEXT = /[&<>\r]/;
const ESC_ATTR = /[&<>"\r\n\t]/;

export function escapeText(value: string): string {
	if (!ESC_TEXT.test(value)) return value;
	return value
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/\r/g, '&#13;');
}

export function escapeAttr(value: string): string {
	if (!ESC_ATTR.test(value)) return value;
	return escapeText(value).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
}

const EMPTY_BINDINGS: ReadonlyMap<string, string> = new Map();

function writeLiteElement(
	el: LiteElement,
	emitted: ReadonlyMap<string, string>,
	out: string[],
): void {
	out.push('<', el.tagName);
	let bound = emitted;
	const bind = (prefix: string, ns: string): void => {
		if (bound === emitted) bound = new Map(emitted);
		(bound as Map<string, string>).set(prefix, ns);
	};
	// Writes the declaration of `prefix` (`''` is the default namespace) unless it is in scope.
	const declare = (prefix: string, ns: string): void => {
		if ((bound.get(prefix) ?? '') === ns) return;
		bind(prefix, ns);
		out.push(prefix ? ` xmlns:${prefix}="` : ' xmlns="', escapeAttr(ns), '"');
	};
	const attrs = el.attrs;
	// First record any namespace declarations explicitly present on this element.
	for (let i = 0; i < attrs.length; i += 2) {
		const name = attrs[i]!;
		if (name === 'xmlns' || name.startsWith('xmlns:')) bind(name.slice(6), attrs[i + 1]!);
	}
	// Emit element attributes in order, synthesizing any inherited attribute prefix bindings just
	// before the attribute that uses them (matching @xmldom/xmldom XMLSerializer).
	for (let i = 0; i < attrs.length; i += 2) {
		const name = attrs[i]!;
		const colon = name.indexOf(':');
		if (colon > 0) {
			const prefix = name.slice(0, colon);
			const ns = prefix !== 'xml' && prefix !== 'xmlns' && el._ns?.get(prefix);
			if (ns) declare(prefix, ns);
		}
		out.push(' ', name, '="', escapeAttr(attrs[i + 1]!), '"');
	}
	// Synthesize inherited namespace declaration for this element's own prefix or default namespace
	// after its explicit attributes (matching @xmldom/xmldom XMLSerializer).
	if (!el.prefix) declare('', el.namespaceURI ?? '');
	else if (el.namespaceURI) declare(el.prefix, el.namespaceURI);
	const kids = el.childNodes;
	if (kids.length === 0) {
		out.push('/>');
		return;
	}
	out.push('>');
	for (let i = 0; i < kids.length; i++) {
		const child = kids[i];
		if (child === undefined) continue;
		if (typeof child === 'string') out.push(escapeText(child));
		else writeLiteElement(child, bound, out);
	}
	out.push('</', el.tagName, '>');
}

/**
 * Fast serializer for a {@link LiteElement} subtree, emitting inherited namespace declarations so
 * the fragment can be parsed standalone. Passing `alreadyBound` omits declarations already in
 * scope on an enclosing root (such as chart root bindings).
 */
export function serializeLiteElement(
	element: LiteElement,
	alreadyBound?: ReadonlyMap<string, string>,
): string {
	const out: string[] = [];
	writeLiteElement(element, alreadyBound ?? EMPTY_BINDINGS, out);
	// A value parsed from a character reference XML cannot carry (`&#1;`) is dropped on the way out.
	return stripNonXml(out.join(''));
}

/** Fast serializer for a {@link LiteDocument}. */
export function serializeLiteDocument(doc: LiteDocument): string {
	return serializeLiteElement(doc.documentElement);
}
