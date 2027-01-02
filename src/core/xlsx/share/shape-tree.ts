// A shape's markup as checked data: `treeOf` takes from an element what the grammar names,
// `isTree` checks what a peer sent, and `treeXml` writes it again. Markup itself never travels.
import { NS, elements, type XmlElement } from '../../xml/index';
import { escapeAttr, escapeText } from '../write/xml-out';
import { isXmlText, shapeGrammar } from './shape-grammar';

/** An element: its name, its attributes (0 for none) and its children, or its text. */
export type Tree = [name: string, attrs: Record<string, string> | 0, ...content: (Tree | string)[]];

const DRAWING_MATH = 'http://schemas.microsoft.com/office/drawing/2010/main';
const STRICT_MATH = 'http://purl.oclc.org/ooxml/officeDocument/math';
const MATH_WRAPPER = 'a14:m';

/** More elements than this in one shape, or deeper than this, stay with their peer. */
const MAX_NODES = 20_000;
const MAX_DEPTH = 64;
const MAX_TEXT = 32_767;

/** The name of an element in the grammar; undefined for one of another namespace. */
function nameOf(element: XmlElement): string | undefined {
	const { localName, namespaceURI } = element;
	if (namespaceURI === NS.a) return shapeGrammar().sheet.has(localName) ? undefined : localName;
	if (namespaceURI === NS.xdr) return shapeGrammar().sheet.has(localName) ? localName : undefined;
	if (namespaceURI === NS.m || namespaceURI === STRICT_MATH) return `m:${localName}`;
	if (namespaceURI === NS.cx) return `cx:${localName}`;
	return namespaceURI === DRAWING_MATH && localName === 'm' ? MATH_WRAPPER : undefined;
}

const isMath = (name: string): boolean => /^m:[A-Za-z]{1,32}$/.test(name);

/** The rule a child gets in the first place from `from` on that takes it. */
function place(rule: string, name: string, from: number): { at: number; rule: string } | undefined {
	const slots = shapeGrammar().rules.get(rule)?.slots ?? [];
	for (let at = from; at < slots.length; at++) {
		const found = slots[at]?.names.get(name);
		if (found !== undefined) return { at, rule: found };
	}
	return undefined;
}

export interface Taken {
	element: XmlElement;
	name: string;
	rule: string;
}

/** The children of `element` that the grammar names, in order. */
export function takenChildren(element: XmlElement, rule: string): Taken[] {
	return elements(element).flatMap((child) => {
		const name = nameOf(child);
		if (name === undefined) return [];
		if (rule === MATH_WRAPPER || isMath(rule)) {
			if (isMath(name)) return [{ element: child, name, rule: name }];
			return name === (rule === 'm:t' ? 'fld' : 'rPr') && rule !== MATH_WRAPPER
				? [{ element: child, name, rule: name }]
				: [];
		}
		const found = place(rule, name, 0);
		return found ? [{ element: child, name, rule: found.rule }] : [];
	});
}

/** The attributes of `element` that the grammar names and whose values it takes. */
export function takenAttributes(
	element: XmlElement,
	rule: string,
	picture?: (element: XmlElement) => string | undefined,
): Record<string, string> {
	const out: Record<string, string> = {};
	if (isMath(rule)) {
		for (const { namespaceURI, localName, value } of Array.from(element.attributes))
			if (
				(namespaceURI === NS.m || namespaceURI === STRICT_MATH) &&
				isMathAttribute(localName, value)
			)
				out[localName] = value;
		return out;
	}
	for (const [name, check] of shapeGrammar().rules.get(rule)?.attrs ?? []) {
		const value = rule === 'blip' && name === 'h' ? picture?.(element) : element.getAttribute(name);
		if (value !== null && value !== undefined && check(value)) out[name] = value;
	}
	return out;
}

const isMathAttribute = (name: string, value: unknown): boolean =>
	/^[A-Za-z]{1,32}$/.test(name) && isXmlText(value, 255);

/**
 * What of `element` can travel. `picture` gives the hash of the picture a fill shows; a fill whose
 * picture cannot travel leaves a tree that `isTree` refuses.
 */
export function treeOf(
	element: XmlElement,
	rule: string,
	picture?: (element: XmlElement) => string | undefined,
	name = rule,
	depth = 0,
): Tree {
	const attrs = takenAttributes(element, rule, picture);
	const tree: Tree = [name, Object.keys(attrs).length ? attrs : 0];
	if (depth > MAX_DEPTH) return tree;
	if (shapeGrammar().rules.get(rule)?.text || (rule === 'm:t' && !elements(element).length)) {
		if (element.textContent) tree.push(element.textContent);
		return tree;
	}
	for (const child of takenChildren(element, rule))
		tree.push(treeOf(child.element, child.rule, picture, child.name, depth + 1));
	return tree;
}

/** Whether `raw` is a tree of the element `rule` that the grammar allows as it is. */
export function isTree(raw: unknown, rule: string): raw is Tree {
	let left = MAX_NODES;
	const check = (node: unknown, name: string, by: string, depth: number): boolean => {
		if (--left < 0 || depth > MAX_DEPTH || !Array.isArray(node) || node[0] !== name) return false;
		const [, attrs, ...content] = node as unknown[];
		const fields =
			attrs === 0
				? []
				: typeof attrs === 'object' && attrs !== null && !Array.isArray(attrs)
					? Object.entries(attrs)
					: undefined;
		if (!fields) return false;
		// The place where an equation is still to be typed is a field.
		const typed = by === 'm:t' && content.length === 1 && Array.isArray(content[0]);
		if (typed) return !fields.length && check(content[0], 'fld', 'fld', depth + 1);
		if (by === 'm:t')
			return (
				mathFields(fields) &&
				content.length <= 1 &&
				content.every((text) => isXmlText(text, MAX_TEXT))
			);
		if (by === MATH_WRAPPER)
			return !fields.length && content.length === 1 && isEquation(content[0], depth);
		if (isMath(by)) {
			return (
				mathFields(fields) &&
				content.every((child) => {
					const tag = Array.isArray(child) ? child[0] : undefined;
					return (
						typeof tag === 'string' &&
						(isMath(tag) || tag === 'rPr') &&
						check(child, tag, tag, depth + 1)
					);
				})
			);
		}
		const found = shapeGrammar().rules.get(by);
		if (!found || found.required.some((key) => !Object.hasOwn(attrs || {}, key))) return false;
		for (const [key, value] of fields)
			if (typeof value !== 'string' || !found.attrs.get(key)?.(value)) return false;
		if (found.text) {
			const [text = ''] = content;
			return content.length <= 1 && typeof text === 'string' && found.text(text);
		}
		let at = 0;
		const missing = (upTo: number, from: number): boolean =>
			found.slots.slice(from, upTo).some((slot) => slot.required);
		for (const child of content) {
			const tag = Array.isArray(child) ? child[0] : undefined;
			const next = typeof tag === 'string' ? place(by, tag, at) : undefined;
			if (!next || missing(next.at, at) || !check(child, tag, next.rule, depth + 1)) return false;
			at = found.slots[next.at]?.many ? next.at : next.at + 1;
		}
		return !missing(found.slots.length, at);
	};
	const isEquation = (node: unknown, depth: number): boolean => {
		const tag = Array.isArray(node) ? node[0] : undefined;
		return (tag === 'm:oMath' || tag === 'm:oMathPara') && check(node, tag, tag, depth + 1);
	};
	const mathFields = (fields: [string, unknown][]): boolean =>
		fields.every(([key, value]) => isMathAttribute(key, value));
	return check(raw, rule, rule, 0);
}

const PREFIXES = `xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"`;

/**
 * The markup of a checked tree; `root` declares the namespaces, `xfrm` is the transform, which is
 * no part of a tree.
 */
export function treeXml([name, attrs, ...content]: Tree, root = false, xfrm = ''): string {
	const math = isMath(name);
	const tag = name.includes(':') ? name : `${shapeGrammar().sheet.has(name) ? 'xdr' : 'a'}:${name}`;
	let out = `<${tag}${root ? ` ${PREFIXES}` : ''}`;
	if (root && tag.startsWith('cx:')) out += ` xmlns:cx="${NS.cx}"`;
	if (name === MATH_WRAPPER) out += ` xmlns:a14="${DRAWING_MATH}" xmlns:m="${NS.m}"`;
	// The writer numbers the shapes of a drawing (`nativeShapeXml`).
	if (name === 'cNvPr') out += ' id="1"';
	for (const [key, value] of Object.entries(attrs || {}))
		// A fill names its picture by a relationship of this peer's own, which the writer adds.
		if (name !== 'blip' || key !== 'h') out += ` ${math ? 'm:' : ''}${key}="${escapeAttr(value)}"`;
	if (tag === 'm:t' && typeof content[0] === 'string') out += ' xml:space="preserve"';
	const inner = content.map((child) =>
		typeof child === 'string' ? escapeText(child) : treeXml(child, false, xfrm),
	);
	if (xfrm && (name === 'spPr' || name === 'grpSpPr')) inner.unshift(xfrm);
	return inner.length ? `${out}>${inner.join('')}</${tag}>` : `${out}/>`;
}

/** The first element of `tree` with this name. A peer can have sent anything as its children. */
export function find(tree: Tree, name: string): Tree | undefined {
	if (tree[0] === name) return tree;
	for (const child of tree.slice(2)) {
		const found = Array.isArray(child) ? find(child as Tree, name) : undefined;
		if (found) return found;
	}
	return undefined;
}

/** The shape and, for one with an equation, the shape shown without Office Math. */
export const equationXml = (shape: Tree, fallback: Tree, xfrm: string): string =>
	`<mc:AlternateContent xmlns:mc="${NS.mc}" ${PREFIXES}><mc:Choice xmlns:a14="${DRAWING_MATH}" Requires="a14">${treeXml(shape, false, xfrm)}</mc:Choice><mc:Fallback>${treeXml(fallback, false, xfrm)}</mc:Fallback></mc:AlternateContent>`;
