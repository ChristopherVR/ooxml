// A small, fast reader for large, plain XML fragments (such as a worksheet's `<sheetData>`) plus
// re-exports of the full-document fast parser (`parseLiteDocument`, `parseReadOnlyXml`) and
// DOM-compatible `LiteElement` / `LiteDocument` primitives.
import type { XmlElement } from './xml';
import { LiteDeclinedError, LiteElement, isXmlSpace } from './lite-node';
import {
	decodeAttribute,
	decodeXmlEntities,
	matchesCloseTag,
	readAttribute,
	skipCommentOrCdata,
} from './lite-doc';
import { normalizeXmlLineEndings } from './line-endings';

export {
	LiteAttrList,
	LiteDeclinedError,
	LiteDocument,
	LiteElement,
	XMLNS_NS,
	XML_NS,
	serializeLiteDocument,
	serializeLiteElement,
	sliceInnerSourceXml,
	sliceSourceXml,
	type LiteAttr,
	type LiteNode,
} from './lite-node';
export {
	parseLiteDocument,
	parseReadOnlyXml,
	type LiteDocumentOptions,
	type ReadOnlyXmlOptions,
} from './lite-doc';

/** Namespaces in scope by prefix (`''` is the default namespace). */
export type LiteNamespaces = Readonly<Record<string, string>>;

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
	const source = normalizeXmlLineEndings(xml);
	const stack: LiteElement[] = [container];
	let pos = 0;
	while (pos < source.length) {
		pos = readNode(source, pos, nsMap, stack);
		if (pos < 0) return undefined;
	}
	return stack.length === 1 ? container : undefined;
}

/**
 * Reads the text from `pos` up to the next markup and that markup (a comment, a CDATA section, a
 * start or an end tag) into the innermost element of `stack`. Returns the position after it, or -1
 * for markup this reader does not handle.
 */
function readNode(
	source: string,
	pos: number,
	nsMap: ReadonlyMap<string, string>,
	stack: LiteElement[],
): number {
	const top = stack[stack.length - 1] as LiteElement;
	const lt = source.indexOf('<', pos);
	const end = lt < 0 ? source.length : lt;
	if (end > pos) {
		const text = decodeXmlEntities(source.slice(pos, end));
		if (text === undefined) return -1;
		top.childNodes.push(text);
	}
	if (lt < 0) return end;
	const next = source.charCodeAt(lt + 1);
	if (next === 33) return skipCommentOrCdata(source, lt, top);
	if (next !== 47) return readStartTag(source, lt + 1, nsMap, top, stack);
	const gt = source.indexOf('>', lt);
	if (gt < 0 || stack.length < 2 || !matchesCloseTag(source, lt + 2, gt, top.tagName)) return -1;
	stack.pop();
	return gt + 1;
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
	const source = normalizeXmlLineEndings(xml);
	const root = new LiteElement('', '', null);
	const level = root.childNodes;
	const stack: LiteElement[] = [root];
	let pos = 0;
	for (;;) {
		if (level.length && stack.length === 1) {
			for (let idx = 0; idx < level.length; idx++) {
				const item = level[idx];
				if (item && typeof item !== 'string') yield item.asElement();
			}
			level.length = 0;
		}
		if (pos >= source.length) break;
		pos = readNode(source, pos, nsMap, stack);
		if (pos < 0) throw new LiteDeclinedError();
	}
	if (stack.length !== 1) throw new LiteDeclinedError();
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
		if (isXmlSpace(code) || code === 62 || code === 47) break;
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
		prefix || null,
	);
	element._ns = namespaces;
	element.parentNode = parent;
	const attrs = element.attrs;
	for (;;) {
		while (i < n && isXmlSpace(source.charCodeAt(i))) i++;
		if (i >= n) return -1;
		const code = source.charCodeAt(i);
		if (code === 62 || code === 47) {
			if (code === 47 && source.charCodeAt(i + 1) !== 62) return -1;
			element._siblingIndex = parent.childNodes.length;
			parent.childNodes.push(element);
			if (code === 47) return i + 2;
			stack.push(element);
			return i + 1;
		}
		const close = readAttribute(source, i, attrs);
		if (close < 0 || !decodeAttribute(source, close, attrs)) return -1;
		const name = attrs[attrs.length - 2]!;
		if (name.startsWith('xmlns')) return -1;
		// The DOM parser rejects an attribute prefix that is not declared (`xml` always is).
		const attrPrefix = name.slice(0, Math.max(name.indexOf(':'), 0));
		if (attrPrefix && attrPrefix !== 'xml' && !namespaces.get(attrPrefix)) return -1;
		i = close + 1;
	}
}
