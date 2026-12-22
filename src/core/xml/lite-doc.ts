// Full-document single-pass fast XML parser producing DOM-compatible read-only `LiteDocument` /
// `LiteElement` trees with namespace scope tracking, inline `XmlParseLimits` and DTD/ENTITY
// enforcement, optional source spans, and transparent `parseReadOnlyXml` fallback to `parseXml`.
import {
	LiteDeclinedError,
	LiteDocument,
	LiteElement,
	XMLNS_NS,
	XML_NS,
	isXmlSpace,
} from './lite-node';
import { normalizeXmlLineEndings } from './line-endings';
import {
	DEFAULT_XML_LIMITS,
	XmlLimitError,
	parseXml,
	withoutByteOrderMark,
	type ParseOptions,
	type XmlDocument,
	type XmlParseLimits,
} from './xml';

/** Options for {@link parseLiteDocument}. */
export interface LiteDocumentOptions {
	/** Format name used in error messages; defaults to `OOXML`. */
	label?: string;
	/** Resource limits enforced inline during the single pass. */
	limits?: XmlParseLimits;
	/** Record `sourceStart`, `sourceEnd`, `innerStart`, and `innerEnd` offsets on elements. */
	recordSpans?: boolean;
}

/** Options for {@link parseReadOnlyXml}. */
export interface ReadOnlyXmlOptions extends ParseOptions {
	/** Record source character spans on parsed `LiteElement` nodes. */
	recordSpans?: boolean;
}

const ENTITIES: ReadonlyMap<string, string> = new Map([
	['amp', '&'],
	['lt', '<'],
	['gt', '>'],
	['quot', '"'],
	['apos', "'"],
]);
const REFERENCE = /&(?:(?:#x([0-9A-Fa-f]+)|#([0-9]+)|([A-Za-z]+));)?/g;
const ATTR_SPACE = /[\t\n\r]/;
const ATTR_SPACE_G = /[\t\n\r]/g;
/** `parseXml` refuses a part holding these anywhere, even quoted in a comment or CDATA. */
const DECLARATIONS = /<!DOCTYPE|<!ENTITY/i;
const EMPTY_NS: ReadonlyMap<string, string> = new Map();

/** Decodes XML entity and numeric character references; returns `undefined` if malformed. */
export function decodeXmlEntities(text: string): string | undefined {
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
				if (
					!(code > 0 && code <= 0x10ffff) ||
					(code >= 0xd800 && code <= 0xdfff) ||
					(code < 0x20 && code !== 0x9 && code !== 0xa && code !== 0xd)
				) {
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

export function matchesCloseTag(
	source: string,
	start: number,
	gt: number,
	tagName: string,
): boolean {
	let end = gt;
	while (end > start && isXmlSpace(source.charCodeAt(end - 1))) end--;
	const len = end - start;
	if (len !== tagName.length) return false;
	for (let i = 0; i < len; i++) {
		if (source.charCodeAt(start + i) !== tagName.charCodeAt(i)) return false;
	}
	return true;
}

/**
 * Reads the attribute whose name starts at `i` and appends its name and its value as written to
 * `attrs`. Returns the position of the closing quote, or -1 when it is not a complete attribute.
 */
export function readAttribute(source: string, i: number, attrs: string[]): number {
	const n = source.length;
	const nameStart = i;
	while (i < n) {
		const code = source.charCodeAt(i);
		if (code === 61 || isXmlSpace(code)) break;
		if (code === 60 || code === 62 || code === 47 || code === 34 || code === 39) return -1;
		i++;
	}
	if (i === nameStart) return -1;
	const name = source.slice(nameStart, i);
	while (i < n && isXmlSpace(source.charCodeAt(i))) i++;
	if (source.charCodeAt(i) !== 61) return -1;
	i++;
	while (i < n && isXmlSpace(source.charCodeAt(i))) i++;
	const quote = source.charCodeAt(i);
	if (quote !== 34 && quote !== 39) return -1;
	const close = source.indexOf(quote === 34 ? '"' : "'", i + 1);
	if (close >= 0) attrs.push(name, source.slice(i + 1, close));
	return close;
}

/**
 * Decodes the value {@link readAttribute} appended last, whose closing quote is at `close`. False
 * for a repeated name, a value XML does not allow, or a quote that nothing separates from what
 * follows.
 */
export function decodeAttribute(source: string, close: number, attrs: string[]): boolean {
	const last = attrs.length - 1;
	const raw = attrs[last]!;
	if (raw.includes('<')) return false;
	for (let k = 0; k < last - 1; k += 2) if (attrs[k] === attrs[last - 1]) return false;
	const value = decodeXmlEntities(ATTR_SPACE.test(raw) ? raw.replace(ATTR_SPACE_G, ' ') : raw);
	if (value === undefined) return false;
	attrs[last] = value;
	const after = source.charCodeAt(close + 1);
	return close + 1 >= source.length || isXmlSpace(after) || after === 62 || after === 47;
}

function utf8ByteLength(text: string): number {
	let bytes = 0;
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code < 0x80) bytes += 1;
		else if (code < 0x800) bytes += 2;
		else if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
			bytes += 4;
			i++;
		} else bytes += 3;
	}
	return bytes;
}

function throwDtdError(label: string): never {
	throw new Error(`${label} XML with DTD or entity declarations is not supported`);
}

/**
 * Reads the comment or CDATA section at `lt` (a `<!`), adding CDATA text to `parent`, and returns
 * the position after it; -1 for other `<!` markup, a CDATA section outside an element, an
 * unterminated section, or a comment with `--` inside or a `-` before its end, which XML forbids.
 * A section quoting a declaration throws when `label` is given and is -1 otherwise (the full parser
 * then decides).
 */
export function skipCommentOrCdata(
	source: string,
	lt: number,
	parent: LiteElement | null,
	label?: string,
): number {
	const cdata = source.startsWith('<![CDATA[', lt);
	if (cdata ? !parent : !source.startsWith('<!--', lt)) return -1;
	const from = lt + (cdata ? 9 : 4);
	const end = source.indexOf(cdata ? ']]>' : '-->', from);
	if (end < 0) return -1;
	const body = source.slice(from, end);
	if (DECLARATIONS.test(body)) {
		if (label !== undefined) throwDtdError(label);
		return -1;
	}
	if (cdata) parent!.childNodes.push(body);
	else if (body.includes('--') || body.endsWith('-')) return -1;
	return end + 3;
}

function resolveNamespaces(
	parentNs: ReadonlyMap<string, string>,
	attrs: string[],
): ReadonlyMap<string, string> {
	const next = new Map(parentNs);
	for (let i = 0; i < attrs.length; i += 2) {
		const name = attrs[i]!;
		const value = attrs[i + 1]!;
		if (name === 'xmlns') {
			if (value === XML_NS || value === XMLNS_NS) throw new LiteDeclinedError();
			if (value) next.set('', value);
			else next.delete('');
		} else if (name.startsWith('xmlns:')) {
			const prefix = name.slice(6);
			if (!prefix || prefix === 'xmlns') throw new LiteDeclinedError();
			if (prefix === 'xml') {
				if (value !== XML_NS) throw new LiteDeclinedError();
				continue;
			}
			if (!value || value === XML_NS || value === XMLNS_NS) throw new LiteDeclinedError();
			next.set(prefix, value);
		}
	}
	return next;
}

function validatePrefixedAttrs(
	attrs: string[],
	nsMap: ReadonlyMap<string, string>,
	prefixedCount: number,
): void {
	let seenExpanded: Set<string> | undefined;
	for (let i = 0; i < attrs.length; i += 2) {
		const name = attrs[i]!;
		const colon = name.indexOf(':');
		if (colon < 0) continue;
		const prefix = name.slice(0, colon);
		const local = name.slice(colon + 1);
		if (!prefix || !local || local.includes(':')) throw new LiteDeclinedError();
		if (prefix === 'xmlns') continue;
		const uri = prefix === 'xml' ? XML_NS : nsMap.get(prefix);
		if (!uri) throw new LiteDeclinedError();
		if (prefixedCount >= 2) {
			seenExpanded ??= new Set();
			const key = `${uri}\0${local}`;
			if (seenExpanded.has(key)) throw new LiteDeclinedError();
			seenExpanded.add(key);
		}
	}
}

/**
 * Single-pass fast parser for a complete XML document. Enforces `XmlParseLimits` and rejects
 * `<!DOCTYPE` / `<!ENTITY` declarations inline, tracks namespace scopes without copying maps on
 * elements that declare no namespaces, and optionally records source character spans.
 * Throws {@link LiteDeclinedError} on exotic or malformed constructs so {@link parseReadOnlyXml}
 * can delegate to `parseXml`.
 */
export function parseLiteDocument(input: string, options: LiteDocumentOptions = {}): LiteDocument {
	const label = options.label ?? 'OOXML';
	const limits = options.limits;
	const maxDepth = limits?.maxDepth ?? DEFAULT_XML_LIMITS.maxDepth;
	const maxNodes = limits?.maxNodes ?? DEFAULT_XML_LIMITS.maxNodes;
	const maxInputBytes = limits?.maxInputBytes;
	const maxAttributeBytes = limits?.maxAttributeBytes;
	const recordSpans = options.recordSpans === true;

	const stripped = withoutByteOrderMark(input);
	// A second BOM is invalid XML; decline so parseXml produces the canonical error.
	if (stripped.charCodeAt(0) === 0xfeff) throw new LiteDeclinedError();
	if (
		maxInputBytes !== undefined &&
		(stripped.length > maxInputBytes ||
			(stripped.length * 3 > maxInputBytes && utf8ByteLength(stripped) > maxInputBytes))
	) {
		throw XmlLimitError.of(label, 'maxInputBytes', maxInputBytes);
	}

	const source = normalizeXmlLineEndings(stripped);
	const n = source.length;
	let pos = 0;

	// Optional leading XML declaration (must appear at position 0 with no preceding whitespace).
	if (source.startsWith('<?xml', 0)) {
		const afterXml = source.charCodeAt(5);
		if (!isXmlSpace(afterXml)) throw new LiteDeclinedError();
		const endDecl = source.indexOf('?>', 5);
		if (endDecl < 0) throw new LiteDeclinedError();
		const declBody = source.slice(5, endDecl);
		if (DECLARATIONS.test(declBody)) throwDtdError(label);
		if (declBody.includes('<') || !/\bversion\s*=\s*(?:"1\.[01]"|'1\.[01]')/.test(declBody))
			throw new LiteDeclinedError();
		pos = endDecl + 2;
	}

	const stack: LiteElement[] = [];
	const nsStack: ReadonlyMap<string, string>[] = [EMPTY_NS];
	let top: LiteElement | null = null;
	let root: LiteElement | null = null;
	let nodes = 0;

	while (pos < n) {
		const lt = source.indexOf('<', pos);
		const end = lt < 0 ? n : lt;
		if (end > pos) {
			if (!top) {
				if (/[^ \t\n\r]/.test(source.slice(pos, end))) throw new LiteDeclinedError();
			} else {
				const rawText = source.slice(pos, end);
				if (rawText.includes(']]>')) throw new LiteDeclinedError();
				const text = decodeXmlEntities(rawText);
				if (text === undefined) throw new LiteDeclinedError();
				top.childNodes.push(text);
			}
		}
		if (lt < 0) break;

		const next = source.charCodeAt(lt + 1);
		if (next === 33) {
			pos = skipCommentOrCdata(source, lt, top, label);
			if (pos < 0) {
				if (DECLARATIONS.test(source.slice(lt, lt + 9))) throwDtdError(label);
				throw new LiteDeclinedError();
			}
			continue;
		}
		if (next === 63) {
			// Processing instructions (other than the leading <?xml?> handled above) decline to parseXml.
			const endPi = source.indexOf('?>', lt + 2);
			if (endPi >= 0 && DECLARATIONS.test(source.slice(lt, endPi + 2))) throwDtdError(label);
			throw new LiteDeclinedError();
		}
		if (next === 47) {
			const gt = source.indexOf('>', lt + 2);
			if (gt < 0 || !top || !matchesCloseTag(source, lt + 2, gt, top.tagName))
				throw new LiteDeclinedError();
			if (recordSpans) {
				top.innerEnd = lt;
				top.sourceEnd = gt + 1;
			}
			stack.pop();
			nsStack.pop();
			top = stack.length > 0 ? stack[stack.length - 1]! : null;
			pos = gt + 1;
			continue;
		}

		// Start tag.
		if (!top && root !== null) throw new LiteDeclinedError();
		let i = lt + 1;
		let colon = -1;
		while (i < n) {
			const code = source.charCodeAt(i);
			if (isXmlSpace(code) || code === 62 || code === 47) break;
			if (code === 58) {
				if (colon >= 0) throw new LiteDeclinedError();
				colon = i;
			} else if (code === 60 || code === 33 || code === 63 || code === 34 || code === 39) {
				throw new LiteDeclinedError();
			}
			i++;
		}
		if (i === lt + 1 || colon === lt + 1 || colon === i - 1) throw new LiteDeclinedError();
		const tagName = source.slice(lt + 1, i);
		const prefix = colon < 0 ? '' : source.slice(lt + 1, colon);
		const localName = colon < 0 ? tagName : source.slice(colon + 1, i);

		nodes++;
		if (nodes > maxNodes) {
			throw XmlLimitError.of(label, 'maxNodes', maxNodes);
		}

		const attrs: string[] = [];
		let hasNsDecl = false;
		let prefixedAttrCount = 0;
		let attrBytes = 0;
		let selfClosing = false;
		let afterTag = -1;

		for (;;) {
			while (i < n && isXmlSpace(source.charCodeAt(i))) i++;
			if (i >= n) throw new LiteDeclinedError();
			const code = source.charCodeAt(i);
			if (code === 62) {
				afterTag = i + 1;
				break;
			}
			if (code === 47) {
				if (source.charCodeAt(i + 1) !== 62) throw new LiteDeclinedError();
				selfClosing = true;
				afterTag = i + 2;
				break;
			}
			const close = readAttribute(source, i, attrs);
			if (close < 0) throw new LiteDeclinedError();
			const name = attrs[attrs.length - 2]!;
			const raw = attrs[attrs.length - 1]!;
			if (maxAttributeBytes !== undefined) {
				attrBytes += raw.length;
				if (attrBytes > maxAttributeBytes) {
					throw XmlLimitError.of(label, 'maxAttributeBytes', maxAttributeBytes);
				}
			}
			if (raw.includes('<') && DECLARATIONS.test(raw)) throwDtdError(label);
			if (!decodeAttribute(source, close, attrs)) throw new LiteDeclinedError();
			if (name === 'xmlns' || name.startsWith('xmlns:')) hasNsDecl = true;
			else if (name.includes(':')) prefixedAttrCount++;
			i = close + 1;
		}

		if (!selfClosing && stack.length + 1 > maxDepth) {
			throw XmlLimitError.of(label, 'maxDepth', maxDepth);
		}

		const parentNs = nsStack[nsStack.length - 1]!;
		const nsMap = hasNsDecl ? resolveNamespaces(parentNs, attrs) : parentNs;
		const elementNs = prefix ? nsMap.get(prefix) : nsMap.get('');
		if (prefix && !elementNs) throw new LiteDeclinedError();
		if (prefixedAttrCount > 0) validatePrefixedAttrs(attrs, nsMap, prefixedAttrCount);

		const element = new LiteElement(tagName, localName, elementNs || null, prefix || null, attrs);
		element._ns = nsMap;
		element.parentNode = top;
		if (recordSpans) {
			element._source = source;
			element.sourceStart = lt;
			element.innerStart = afterTag;
			if (selfClosing) element.innerEnd = element.sourceEnd = afterTag;
		}

		if (top) {
			element._siblingIndex = top.childNodes.length;
			top.childNodes.push(element);
		} else root = element;

		if (!selfClosing) {
			stack.push(element);
			nsStack.push(nsMap);
			top = element;
		}
		pos = afterTag;
	}

	if (stack.length !== 0 || !root) throw new LiteDeclinedError();
	return new LiteDocument(root, source);
}

function isLimitsOnly(options: ReadOnlyXmlOptions | XmlParseLimits): options is XmlParseLimits {
	return (
		'maxDepth' in options ||
		'maxNodes' in options ||
		'maxInputBytes' in options ||
		'maxAttributeBytes' in options
	);
}

/**
 * Parses an XML document for read-only traversal using {@link parseLiteDocument}, transparently
 * falling back to {@link parseXml} when {@link LiteDeclinedError} is thrown on exotic constructs.
 * Security errors (DTD/ENTITY declarations, {@link XmlLimitError}) are never swallowed.
 */
export function parseReadOnlyXml(
	source: string,
	options?: ReadOnlyXmlOptions | XmlParseLimits,
): XmlDocument {
	const resolved: ReadOnlyXmlOptions = options
		? isLimitsOnly(options)
			? { limits: options }
			: options
		: {};
	if (resolved.warningsAsErrors || resolved.onWarning) return parseXml(source, resolved);
	try {
		return parseLiteDocument(source, resolved).asDocument();
	} catch (error) {
		if (error instanceof LiteDeclinedError) return parseXml(source, resolved);
		throw error;
	}
}
