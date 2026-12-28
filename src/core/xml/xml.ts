import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { installXmldomGrammarCache } from './xmldom-grammar-cache';
import {
	LiteDocument,
	LiteElement,
	isXmlSpace,
	serializeLiteDocument,
	serializeLiteElement,
	stripNonXml,
	type LiteNode,
} from './lite-node';
import { NS } from './namespaces';
import { normalizeXmlLineEndings } from './line-endings';

export type XmlDocument = Document;
export type XmlElement = Element;
export type XmlNode = Node;
type XmldomNode = Parameters<InstanceType<typeof XMLSerializer>['serializeToString']>[0];

export interface XmlParseLimits {
	/** Maximum element nesting depth; defaults to {@link DEFAULT_XML_LIMITS}. */
	maxDepth?: number;
	/** Maximum number of element start tags in one part; defaults to {@link DEFAULT_XML_LIMITS}. */
	maxNodes?: number;
	/** Maximum input size in bytes (when set). */
	maxInputBytes?: number;
	/** Maximum total attribute bytes on a single element (when set). */
	maxAttributeBytes?: number;
}

export interface ParseOptions {
	/** Names the document kind in error messages (`Invalid DOCX XML: ...`); defaults to `OOXML`. */
	label?: string;
	/** Resource limits checked by a linear pre-scan before the DOM is built. */
	limits?: XmlParseLimits;
	/** Reject recoverable parser warnings as well as errors (for user-supplied XML formulas). */
	warningsAsErrors?: boolean;
	/** Observe recoverable warnings from the DOM parser. */
	onWarning?: (message: string) => void;
}

/** Defaults far above any real OOXML part, low enough to stop stack and memory exhaustion. */
export const DEFAULT_XML_LIMITS: Readonly<{
	maxDepth: number;
	maxNodes: number;
	maxInputBytes: number;
	maxAttributeBytes: number;
}> = {
	maxDepth: 512,
	maxNodes: 5_000_000,
	maxInputBytes: 256 * 1024 * 1024,
	maxAttributeBytes: 64 * 1024 * 1024,
};

/**
 * Thrown when an XML part breaks one of its {@link XmlParseLimits}: `limit` is the one that was
 * exceeded and `maximum` its value. `of` words the message.
 */
export class XmlLimitError extends Error {
	readonly code = 'xml-limit';
	readonly limit: keyof XmlParseLimits;
	readonly maximum: number;
	constructor(message: string, limit: keyof XmlParseLimits, maximum: number) {
		super(message);
		this.name = 'XmlLimitError';
		this.limit = limit;
		this.maximum = maximum;
	}

	static of(label: string, limit: keyof XmlParseLimits, maximum: number): XmlLimitError {
		const broken = {
			maxDepth: `nesting depth limit of ${maximum}`,
			maxNodes: `limit of ${maximum} elements`,
			maxInputBytes: `input size limit of ${maximum} bytes`,
			maxAttributeBytes: `attribute size limit of ${maximum} bytes`,
		};
		return new XmlLimitError(`${label} XML exceeds the ${broken[limit]}`, limit, maximum);
	}
}

/**
 * The position after a tag whose name ends at `i`, or -1 when it is not a complete tag. Names and
 * values never contain '<', so an unterminated tag stops at the next one.
 */
function tagEnd(
	xml: string,
	i: number,
	closing: boolean,
	label: string,
	maxAttributeBytes: number | undefined,
): number {
	const len = xml.length;
	let attrBytes = 0;
	for (;;) {
		while (i < len && isXmlSpace(xml.charCodeAt(i))) i++;
		if (i >= len) return -1;
		const c = xml.charCodeAt(i);
		if (c === 62) return i + 1;
		if (c === 47) return xml.charCodeAt(i + 1) === 62 ? i + 2 : -1;
		if (c === 60 || closing) return -1;
		// Attribute name up to '=' or whitespace
		const attrStart = i;
		while (i < len) {
			const ac = xml.charCodeAt(i);
			if (isXmlSpace(ac) || ac === 61 || ac === 47 || ac === 62 || ac === 60) break;
			i++;
		}
		if (i === attrStart) return -1;
		while (i < len && isXmlSpace(xml.charCodeAt(i))) i++;
		if (xml.charCodeAt(i) !== 61) return -1;
		i++;
		while (i < len && isXmlSpace(xml.charCodeAt(i))) i++;
		const quote = xml.charCodeAt(i);
		if (quote !== 34 && quote !== 39) return -1;
		const valStart = ++i;
		for (; i < len; i++) {
			const vc = xml.charCodeAt(i);
			if (vc === quote) break;
			if (vc === 60) return -1;
		}
		if (i < len && maxAttributeBytes !== undefined) {
			attrBytes += i - valStart;
			if (attrBytes > maxAttributeBytes)
				throw XmlLimitError.of(label, 'maxAttributeBytes', maxAttributeBytes);
		}
		i++;
	}
}

/**
 * Linear pre-scan of the markup: throws an {@link XmlLimitError} when nesting depth or the
 * element count exceeds `limits`.
 * It does not check well-formedness; the DOM parser still does that afterwards.
 */
export function checkXmlLimits(xml: string, label: string, limits: XmlParseLimits = {}): void {
	const maxDepth = limits.maxDepth ?? DEFAULT_XML_LIMITS.maxDepth;
	const maxNodes = limits.maxNodes ?? DEFAULT_XML_LIMITS.maxNodes;
	const maxInputBytes = limits.maxInputBytes;
	const maxAttributeBytes = limits.maxAttributeBytes;
	const len = xml.length;
	if (maxInputBytes !== undefined && len > maxInputBytes)
		throw XmlLimitError.of(label, 'maxInputBytes', maxInputBytes);
	let depth = 0;
	let nodes = 0;
	let at = xml.indexOf('<');
	while (at !== -1) {
		const next = xml.charCodeAt(at + 1);
		// Comments (<!--), CDATA (<![CDATA[) and processing instructions (<?) are skipped whole.
		if (next === 33 || next === 63) {
			const open = ['<?', '<!--', '<![CDATA['].findIndex((start) => xml.startsWith(start, at));
			if (open < 0) at = xml.indexOf('<', at + 1);
			else {
				const end = xml.indexOf(['?>', '-->', ']]>'][open]!, at + [2, 4, 9][open]!);
				if (end === -1) return;
				at = xml.indexOf('<', end + 2);
			}
			continue;
		}
		const closing = next === 47;
		let i = closing ? at + 2 : at + 1;
		// Tag name: at least one char that is not whitespace, '/', '>' or '<'.
		const nameStart = i;
		while (i < len) {
			const c = xml.charCodeAt(i);
			if (isXmlSpace(c) || c === 47 || c === 62 || c === 60) break;
			i++;
		}
		if (i === nameStart || i >= len) {
			at = xml.indexOf('<', at + 1);
			continue;
		}
		i = tagEnd(xml, i, closing, label, maxAttributeBytes);
		if (i < 0) {
			at = xml.indexOf('<', at + 1);
			continue;
		}
		at = xml.indexOf('<', i);
		if (closing) {
			depth--;
			continue;
		}
		nodes++;
		if (nodes > maxNodes) throw XmlLimitError.of(label, 'maxNodes', maxNodes);
		// Only `/>` leaves a slash before the bracket: the scan refuses one anywhere else.
		if (xml.charCodeAt(i - 2) !== 47 && ++depth > maxDepth)
			throw XmlLimitError.of(label, 'maxDepth', maxDepth);
	}
}

// Parsing turns the CRLF that Office writes after a part's XML declaration into LF (XML
// end-of-line handling); a document parsed from such a part is written back with its CRLF.
const CRLF_DECLARATION = /^<\?xml[^>]*\?>\r\n/;
const crlfDeclarations = new WeakSet<XmlNode>();
const xmlSerializer = new XMLSerializer();
installXmldomGrammarCache();

/** `text` without the byte order mark that may open a decoded document; it is not markup. */
export const withoutByteOrderMark = (text: string): string =>
	text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;

/**
 * Parses an XML part into a DOM document. A leading byte order mark is ignored. Parse errors throw
 * (warnings do not), a missing root throws, and DTD or entity declarations are rejected outright
 * (no external or expanded entities).
 */
export function parseXml(source: string, options: ParseOptions = {}): XmlDocument {
	const xml = withoutByteOrderMark(source);
	const label = options.label ?? 'OOXML';
	if (/<!DOCTYPE|<!ENTITY/i.test(xml))
		throw new Error(`${label} XML with DTD or entity declarations is not supported`);
	checkXmlLimits(xml, label, options.limits);
	let parseError = '';
	let parsed: XmlDocument;
	try {
		parsed = new DOMParser({
			locator: false,
			normalizeLineEndings: normalizeXmlLineEndings,
			onError: (level, message) => {
				if (level === 'warning') options.onWarning?.(message);
				if (level !== 'warning' || options.warningsAsErrors) parseError = message;
			},
		}).parseFromString(xml, 'application/xml') as unknown as XmlDocument;
	} catch (error) {
		throw new Error(
			`Invalid ${label} XML: ${error instanceof Error ? error.message : String(error)}`,
			{ cause: error },
		);
	}
	if (parseError || !parsed.documentElement)
		throw new Error(`Invalid ${label} XML: ${parseError || 'missing root element'}`);
	if (CRLF_DECLARATION.test(xml)) crlfDeclarations.add(parsed);
	return parsed;
}

export const buildXml = (node: XmlNode): string => {
	if (node instanceof LiteElement) return serializeLiteElement(node);
	if (node instanceof LiteDocument) return serializeLiteDocument(node);
	// xmldom writes text and attribute values as given; a character XML cannot carry would make
	// the part unreadable, so it is dropped here (writers that can encode it do so before).
	const xml = stripNonXml(xmlSerializer.serializeToString(node as unknown as XmldomNode));
	return crlfDeclarations.has(node) ? xml.replace(/^(<\?xml[^>]*\?>)\n/, '$1\r\n') : xml;
};

/**
 * Has the document of `root` written as a clone of it would be: with a plain line break after its
 * XML declaration. An edit that stopped cloning a part then still saves the same bytes.
 */
export const writeLikeCopy = (root: XmlElement): XmlElement => {
	crlfDeclarations.delete(root.ownerDocument as unknown as XmlNode);
	return root;
};

export const isElement = (node: Node): node is XmlElement => node.nodeType === 1;
export function elements(parent: ParentNode): XmlElement[] {
	const result: XmlElement[] = [];
	const nodes = parent.childNodes;
	for (let index = 0; index < nodes.length; index++) {
		const node = nodes[index];
		if (node && isElement(node)) result.push(node);
	}
	return result;
}
export const textContent = (element: XmlElement): string => element.textContent ?? '';
export const makeNS = (doc: XmlDocument, ns: string, qualified: string): XmlElement =>
	doc.createElementNS(ns, qualified);

/**
 * Whether `element` has local name `local` in namespace `ns`. With `lenient`, an element with no
 * namespace also matches (hand-written test XML and some tools omit declarations).
 */
export function named(
	element: XmlElement | null | undefined,
	local: string,
	ns: string,
	lenient = true,
): boolean {
	if (!element || element.localName !== local) return false;
	return element.namespaceURI === ns || (lenient && !element.namespaceURI);
}

/** Direct child elements named `local` in `ns`. */
export function children(
	parent: ParentNode,
	local: string,
	ns: string,
	lenient = true,
): XmlElement[] {
	const result: XmlElement[] = [];
	const nodes = parent.childNodes;
	for (let index = 0; index < nodes.length; index++) {
		const node = nodes[index];
		if (node && node.nodeType === 1 && named(node as XmlElement, local, ns, lenient))
			result.push(node as XmlElement);
	}
	return result;
}

/** The first direct child element named `local` in `ns`. */
export function first(
	parent: ParentNode | null | undefined,
	local: string,
	ns: string,
	lenient = true,
): XmlElement | undefined {
	if (!parent) return undefined;
	const nodes = parent.childNodes;
	for (let index = 0; index < nodes.length; index++) {
		const node = nodes[index];
		if (node && isElement(node) && named(node, local, ns, lenient)) return node;
	}
	return undefined;
}

/** An attribute by namespace and local name, falling back to the `prefix:local` form. */
export function attr(
	element: XmlElement | null | undefined,
	local: string,
	ns: string,
	prefix: string,
): string | undefined {
	return (
		element?.getAttributeNS(ns, local) ?? element?.getAttribute(`${prefix}:${local}`) ?? undefined
	);
}

/** `r:id`-style relationship attribute (`id`, `embed`, `link`...) on an element. */
export const relAttr = (element: XmlElement | null | undefined, local: string) =>
	attr(element, local, NS.r, 'r');

/**
 * Descendant elements of `root` (not `root` itself) in document order, like
 * `getElementsByTagNameNS(ns, local)` but one iterative walk without the live list, which the
 * DOM library re-walks and allocates a frame per node for. `visit` returns nothing; the matches
 * are handed over one by one so callers need no intermediate array.
 */
export function forEachDescendantNS(
	root: ParentNode,
	matches: (element: XmlElement) => boolean,
	visit: (element: XmlElement) => void,
): void {
	if (root instanceof LiteElement || root instanceof LiteDocument) {
		const stack: LiteNode[] =
			root instanceof LiteDocument ? [root.documentElement] : [...root.childNodes].reverse();
		while (stack.length > 0) {
			const el = stack.pop()!;
			if (typeof el === 'string') continue;
			const xmlEl = el.asElement();
			if (matches(xmlEl)) visit(xmlEl);
			const children = el.childNodes;
			for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]!);
		}
		return;
	}
	let node: Node | null = root.firstChild;
	while (node) {
		if (node.nodeType === 1 && matches(node as XmlElement)) visit(node as XmlElement);
		if (node.firstChild) node = node.firstChild;
		else {
			while (node && node !== (root as Node) && !node.nextSibling) node = node.parentNode;
			node = node && node !== (root as Node) ? node.nextSibling : null;
		}
	}
}
