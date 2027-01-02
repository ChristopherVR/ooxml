// An `<svg>` element of a mail body as well-formed XML: HTML lets a writer leave out quotes, end
// tags and namespaces, and ignores the case of SVG names. Scripts, style sheets (read with the
// body's own) and foreign elements are left out, and every name and value is written again, so
// nothing of the original markup reaches the XML parser unescaped.

import { decodeHtmlEntities } from '../text/html-tokens';

/** SVG names with capitals, which HTML matches whatever their case. */
const CASED = new Map(
	(
		'clipPath clipPathUnits gradientTransform gradientUnits linearGradient lengthAdjust ' +
		'markerHeight markerUnits markerWidth maskContentUnits maskUnits patternContentUnits ' +
		'patternTransform patternUnits preserveAspectRatio radialGradient ' +
		'refX refY spreadMethod textLength textPath viewBox'
	)
		.split(' ')
		.map((name) => [name.toLowerCase(), name]),
);
const cased = (name: string) => CASED.get(name.toLowerCase()) ?? name.toLowerCase();

/** Elements left out with their content: they run, style, describe or embed. */
const DROPPED = new Set([
	'script',
	'style',
	'title',
	'desc',
	'metadata',
	'foreignobject',
	'animate',
	'animatetransform',
	'animatemotion',
	'set',
]);

export const SVG_MARKUP_LIMITS = {
	maxLength: 1024 * 1024,
	maxElements: 5000,
	maxDepth: 48,
	/** Of one element; every look at one goes through all of them. One more is kept, as a sign. */
	maxAttributes: 100,
} as const;

const escapeXml = (text: string) =>
	text
		// XML has no place for control characters, escaped or not.
		.replace(/[^\t\n\r\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, '')
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;');

const TAG = /<(?:!--[\s\S]*?(?:-->|$)|(\/?)([a-z][\w:-]{0,63})((?:[^<>"']|"[^"]*"|'[^']*')*)>)/gi;
const ATTRIBUTE = /([a-z_][\w:.-]{0,63})\s{0,16}=\s{0,16}(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))/gi;

function attributes(text: string): string {
	const seen = new Set<string>();
	let out = '';
	for (const match of text.matchAll(ATTRIBUTE)) {
		const written = match[1]!.toLowerCase();
		const name = written === 'xlink:href' ? 'href' : cased(written);
		// Other prefixes name an editor's private data, and `data-` steers the PDF writer.
		if (name.includes(':') || /^(?:on|data-|xmlns)/.test(name) || seen.has(name)) continue;
		if (seen.size > SVG_MARKUP_LIMITS.maxAttributes) break;
		seen.add(name);
		out += ` ${name}="${escapeXml(decodeHtmlEntities(match[2] ?? match[3] ?? match[4] ?? ''))}"`;
	}
	return out;
}

/** `markup` as XML, or `undefined` when it is no `<svg>` or too large to draw. */
export function svgXml(markup: string): string | undefined {
	if (markup.length > SVG_MARKUP_LIMITS.maxLength) return undefined;
	const open: string[] = [];
	let dropped = '';
	let nested = 0;
	let elements = 0;
	let out = '';
	let at = 0;
	for (const tag of markup.matchAll(TAG)) {
		if (!dropped && open.length) out += escapeXml(decodeHtmlEntities(markup.slice(at, tag.index)));
		at = tag.index + tag[0].length;
		if (!tag[2]) continue;
		const name = cased(tag[2]);
		const selfClosing = tag[3]!.trimEnd().endsWith('/');
		if (dropped) {
			if (name !== dropped || selfClosing) continue;
			nested += tag[1] ? -1 : 1;
			if (!nested) dropped = '';
			continue;
		}
		if (tag[1]) {
			const index = open.lastIndexOf(name);
			if (index < 0) continue;
			for (const closed of open.splice(index).reverse()) out += `</${closed}>`;
			if (!open.length) return out;
			continue;
		}
		if (!open.length && name !== 'svg') return undefined;
		if (DROPPED.has(name) || name.includes(':')) {
			if (selfClosing) continue;
			dropped = name;
			nested = 1;
			continue;
		}
		if (++elements > SVG_MARKUP_LIMITS.maxElements || open.length >= SVG_MARKUP_LIMITS.maxDepth)
			return undefined;
		const space = open.length ? '' : ' xmlns="http://www.w3.org/2000/svg"';
		out += `<${name}${space}${attributes(tag[3]!)}${selfClosing ? '/' : ''}>`;
		if (!selfClosing) open.push(name);
		else if (!open.length) return out;
	}
	for (const closed of open.reverse()) out += `</${closed}>`;
	return out || undefined;
}
