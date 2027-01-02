// Whether an SVG file is a picture and nothing else: no script, no animation of an address, nothing
// that it loads. For a picture that somebody else put on the clipboard. The file is read as markup, not
// searched as text: an entity, a CSS escape or another encoding would hide what it does from a search.
import { decodeXmlBytesStrict } from '../../xml/decode-strict';
import { xmlEncodingOf } from '../../xml/decode';
import { isElement, parseXml, type XmlElement, type XmlNode } from '../../xml/index';
import { SVG_NAMESPACE } from '../svg-elements';

/** Deeper and with more elements than what a program for drawings writes. */
const LIMITS = { maxDepth: 256, maxNodes: 200_000 } as const;
/** What runs or holds a page, in whatever namespace. */
const ACTIVE: ReadonlySet<string> = new Set(
	'script handler listener foreignobject iframe audio video embed object canvas'.split(' '),
);
/** Namespaces with elements that a browser acts on inside a picture. */
const ACTING: ReadonlySet<string> = new Set([
	'http://www.w3.org/1999/xhtml',
	'http://www.w3.org/1998/Math/MathML',
	'http://www.w3.org/1999/XSL/Transform',
	'http://www.w3.org/2001/xml-events',
]);
const XMLNS = 'http://www.w3.org/2000/xmlns/';
/** Characters of an XML declaration; one that is longer is not read. */
const MAX_DECLARATION = 1024;
const ENCODING = /\bencoding\s*=\s*["']([^"']*)/giu;

/** An address in the picture itself, or the data of another picture. */
const OWN_ADDRESS = /^(?:#|data:image\/(?:png|jpe?g|gif)[;,]|$)/iu;
/** What loads something in a style, but for `url(#id)`. */
const LOADS = /@import|(?:image-set|image|src)\(|url\((?!\s*(?:["']\s*)?#)/iu;
const CSS_ESCAPE = /\\(?:([\da-f]{1,6})\s?|([^]))/giu;

/** Whether the style, or the value of an attribute that is one, `text` loads anything. */
const loads = (text: string): boolean =>
	LOADS.test(text) ||
	(text.includes('\\') &&
		LOADS.test(
			text.replace(CSS_ESCAPE, (_all, code: string | undefined, other: string | undefined) => {
				const point = code ? Number.parseInt(code, 16) : 0;
				return other ?? (point < 0x110000 ? String.fromCodePoint(point) : '');
			}),
		));

function isStillAttribute({ namespaceURI, localName, value }: Attr): boolean {
	if (namespaceURI === XMLNS) return true;
	const name = localName.toLowerCase();
	if (name === 'href' || name === 'src') return OWN_ADDRESS.test(value.trim());
	// An address is not to be animated, nor is another base given to those in the picture.
	if (name === 'base') return false;
	if (name === 'attributename') return !/href|^on/iu.test(value);
	return Boolean(namespaceURI) || !(name.startsWith('on') || loads(value));
}

/** A style sheet is its own text; markup between the pieces would be read in more than one way. */
function isStillStyle(style: XmlElement): boolean {
	let text = '';
	for (let node = style.firstChild; node; node = node.nextSibling) {
		if (node.nodeType !== 3 && node.nodeType !== 4) return false;
		text += node.nodeValue ?? '';
	}
	return !loads(text);
}

const isStillElement = (element: XmlElement): boolean => {
	const name = element.localName.toLowerCase();
	return (
		!ACTIVE.has(name) &&
		!ACTING.has(element.namespaceURI ?? '') &&
		Array.from(element.attributes).every(isStillAttribute) &&
		(name !== 'style' || isStillStyle(element))
	);
};

/** The nodes below `root`, which are also those beside and above the element of the picture. */
function* nodesOf(root: XmlNode): Generator<XmlNode> {
	let node = root.firstChild;
	while (node) {
		yield node;
		let next: XmlNode | null = node.firstChild;
		for (let up: XmlNode | null = node; !next && up && up !== root; up = up.parentNode)
			next = up.nextSibling;
		node = next as typeof node;
	}
}

/** Whether `text` says that it is in another encoding than UTF-8, or could say so. */
function declaresOther(text: string): boolean {
	if (!/^\uFEFF?<\?xml/u.test(text)) return false;
	const end = text.indexOf('?>');
	if (end < 0 || end > MAX_DECLARATION) return true;
	return [...text.slice(0, end).matchAll(ENCODING)].some(([, name]) => !/^utf-?8$/iu.test(name!));
}

/** `text` of an SVG file when it is markup in UTF-8; `undefined` for another encoding. */
export function svgText(bytes: Uint8Array): string | undefined {
	if (xmlEncodingOf(bytes) !== 'utf-8') return undefined;
	try {
		const text = decodeXmlBytesStrict(bytes);
		return declaresOther(text) ? undefined : text;
	} catch {
		return undefined;
	}
}

/** Whether `text` is an SVG picture that runs nothing and loads nothing. */
export function isStillSvg(text: string): boolean {
	try {
		const svg = parseXml(text, { label: 'SVG', warningsAsErrors: true, limits: LIMITS });
		const { documentElement: root } = svg;
		if (root.localName !== 'svg' || root.namespaceURI !== SVG_NAMESPACE) return false;
		for (const node of nodesOf(svg))
			// An instruction can name a style sheet.
			if (isElement(node) ? !isStillElement(node) : node.nodeType === 7 && node.nodeName !== 'xml')
				return false;
		return true;
	} catch {
		return false;
	}
}
