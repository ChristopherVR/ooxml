// A mail body's HTML made safe to open in a browser, without a DOM: an allow-list of elements and
// attributes, inline styles and `<style>` rules without anything that loads or runs (`url()`,
// `expression()`, `@import`, escapes, `position`, and what moves a box out of its place: transforms,
// `z-index`, filters and negative margins), links only to web, mail and telephone
// addresses, and pictures only as `data:` URLs (`cid:` pictures are inlined by the caller; a
// picture on the web becomes its description). Scripts, event handlers, forms, frames, objects
// and embedded documents never pass; the shared tokenizer drops their content. The content of
// `<noscript>` is kept and sanitised like the rest, without the element: the document runs no scripts.

import { parseDeclarations, readStyleRules } from '../text/css-rules';
import { tokenizeHtml } from '../text/html-tokens';
import { MAX_CSS_RULES } from './html-style';

const ELEMENTS = new Set(
	(
		'a abbr address article aside b bdi bdo big blockquote br caption center cite code col colgroup ' +
		'dd del dfn div dl dt em figcaption figure font footer h1 h2 h3 h4 h5 h6 header hr i img ins kbd ' +
		'li main mark nav ol p pre q s samp section small span strike strong sub sup table tbody td tfoot ' +
		'th thead time tr tt u ul var wbr'
	).split(' '),
);
const VOID = new Set(['br', 'hr', 'img', 'col', 'wbr']);
const ATTRIBUTES = new Set(
	(
		'style class title dir lang align valign width height bgcolor color face size border ' +
		'cellpadding cellspacing colspan rowspan alt start type nowrap span scope'
	).split(' '),
);
const FUNCTIONS = new Set(['rgb', 'rgba', 'hsl', 'hsla', 'calc']);
/** The functions of grid track lists. */
const GRID_FUNCTIONS = new Set([...FUNCTIONS, 'repeat', 'minmax', 'fit-content', 'min']);
/** No grid of a mail body has more tracks; a browser would lay out millions. */
const MAX_TRACKS = 1000;
const MAX_DEPTH = 64;

export const BODY_CLASS = 'ooxml-email-body';

const outputName = (name: string) => (name === 'body' || name === 'html' ? 'div' : name);

const escapeText = (text: string) =>
	text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
export const escapeHtml = (text: string) => escapeText(text).replace(/"/g, '&quot;');

/** Whether `value` ends inside a quoted string, which would let it run into what follows. */
function unbalancedQuotes(value: string): boolean {
	let quote = '';
	for (const char of value)
		if (quote) {
			if (char === quote) quote = '';
		} else if (char === '"' || char === "'") quote = char;
	return quote !== '';
}

/** A CSS value that cannot load, run or escape its declaration. */
function safeValue(value: string, functions = FUNCTIONS): boolean {
	if (
		value.length > 1024 ||
		/[\\<>{}@]|\/\*|expression|javascript:|vbscript:|binding|behavior/i.test(value) ||
		unbalancedQuotes(value)
	)
		return false;
	for (const call of value.matchAll(/([a-z-]*)\s*\(/gi))
		if (!functions.has(call[1]!.toLowerCase())) return false;
	return true;
}

/** Whether a grid value repeats its tracks a plain number of times and names at most `MAX_TRACKS`. */
function fewTracks(value: string): boolean {
	/** The tracks named since each open parenthesis, and how often those are repeated. */
	const open = [{ tracks: 0, times: 1 }];
	for (const [part, name, count] of value.matchAll(
		/(repeat\s*)?\(\s*(?:(\d{1,3}|auto-fill|auto-fit)\s*,)?|\)|[^\s()]+?(?=repeat\s*\(|[\s()]|$)/gi,
	)) {
		if (name && !count) return false;
		if (part === ')') {
			const { tracks, times } = open.length > 1 ? open.pop()! : { tracks: 0, times: 1 };
			open.at(-1)!.tracks += tracks * times;
		} else if (part.includes('(')) open.push({ tracks: 0, times: Number(count) || 1 });
		else open.at(-1)!.tracks++;
	}
	return open.every(({ tracks, times }) => tracks * times <= MAX_TRACKS);
}

/**
 * Properties that take a box out of its place, so the body could paint over the trusted header
 * above it: positioning, transforms, stacking and filters.
 */
const MOVING =
	/^(?:position|inset(?:-.*)?|transform(?:-.*)?|translate|rotate|scale|zoom|z-index|filter|backdrop-filter|perspective(?:-.*)?|offset(?:-.*)?)$/;

/** A margin that pulls its box up or sideways over what comes before it. */
const negativeMargin = (name: string, value: string) =>
	name.startsWith('margin') && /-|calc\s*\(/i.test(value);

/** Declarations as a style attribute, unsafe ones dropped. `!important` is dropped too. */
export function sanitizeStyle(style: string): string {
	const out: string[] = [];
	for (const [name, raw] of parseDeclarations(style)) {
		const value = raw.replace(/(?<!\s)\s*!\s*important\s*$/i, '');
		if (!/^-?[a-z][a-z-]{0,40}$/.test(name) || MOVING.test(name)) continue;
		const grid = name.startsWith('grid');
		if (!safeValue(value, grid ? GRID_FUNCTIONS : FUNCTIONS) || (grid && !fewTracks(value)))
			continue;
		if (negativeMargin(name, value)) continue;
		out.push(`${name}:${value}`);
	}
	return out.join(';');
}

/** A link target a reader may follow: web, mail and telephone addresses and in-page anchors. */
export function safeHref(href: string): string | undefined {
	// Browsers ignore control characters and white space inside a scheme.
	const compact = href.replace(/[\u0000- \u007f]+/g, '');
	return /^(?:https?:|mailto:|tel:|#)/i.test(compact) && compact.length <= 2048
		? compact
		: undefined;
}

const DATA_PICTURE = /^data:image\/(?:png|jpeg|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i;

export const isRasterPictureDataUrl = (data: string): boolean => DATA_PICTURE.test(data);

export interface SanitizeOptions {
	/** The embedded data URL, `null` when over budget, or `undefined` if unavailable. */
	picture(src: string): string | null | undefined;
	maxTokens?: number;
}

export interface SanitizedHtml {
	/** The body's markup, to sit inside an element with class `BODY_CLASS`. */
	html: string;
	/** The body's `<style>` rules, scoped to that element. */
	css: string;
	/** Pictures left out because they are remote, unavailable, or over budget. */
	pictures: { remote: number; missing: number; limited: number };
}

function attributes(
	name: string,
	attrs: Map<string, string>,
	options: SanitizeOptions,
	counts: SanitizedHtml['pictures'],
) {
	let out = '';
	for (const [key, raw] of attrs) {
		let value: string | undefined = raw;
		if (key === 'style') value = sanitizeStyle(raw) || undefined;
		else if (key === 'class')
			value =
				raw
					.split(/\s+/)
					.filter((part) => /^[\w-]{1,64}$/.test(part) && !part.startsWith('ooxml-email'))
					.join(' ') || undefined;
		else if (key === 'bgcolor' || key === 'color')
			value = /^#?[\w]{1,20}$/.test(raw.trim()) ? raw.trim() : undefined;
		else if (!ATTRIBUTES.has(key)) value = undefined;
		if (value !== undefined) out += ` ${key}="${escapeHtml(value)}"`;
	}
	if (name === 'a') {
		const href = safeHref(attrs.get('href') ?? '');
		if (href) out += ` href="${escapeHtml(href)}" rel="noopener noreferrer"`;
	}
	if (name === 'img') {
		const src = attrs.get('src') ?? '';
		const data = /^(?:cid|data):/i.test(src) ? options.picture(src) : undefined;
		if (data === null) {
			counts.limited++;
			return undefined;
		}
		if (!data || !isRasterPictureDataUrl(data)) {
			if (/^(?:cid|data):/i.test(src)) counts.missing++;
			else counts.remote++;
			return undefined;
		}
		out += ` src="${escapeHtml(data)}"`;
	}
	return out;
}

/** The safe markup and scoped style rules of a mail body. */
export function sanitizeEmailHtml(html: string, options: SanitizeOptions): SanitizedHtml {
	const pictures = { remote: 0, missing: 0, limited: 0 };
	const stack: string[] = [];
	let out = '';
	for (const token of tokenizeHtml(html, options.maxTokens ?? 200_000, { noscript: true })) {
		if (token.kind === 'text') {
			out += escapeText(token.text);
			continue;
		}
		if (token.kind === 'conditional') continue;
		// The body and root elements become a block, keeping their background and font.
		const name = outputName(token.name);
		if (token.kind === 'close') {
			const at = stack.lastIndexOf(token.name);
			if (at < 0) continue;
			while (stack.length > at) out += `</${outputName(stack.pop()!)}>`;
			continue;
		}
		if (!ELEMENTS.has(name)) continue;
		const attrs = attributes(name, token.attrs, options, pictures);
		if (attrs === undefined) {
			// A picture that is not shown: its description stands in.
			const alt = token.attrs.get('alt');
			if (alt) out += `<span class="ooxml-email-picture">[${escapeText(alt)}]</span>`;
			continue;
		}
		if (VOID.has(name)) {
			out += `<${name}${attrs}>`;
			continue;
		}
		if (token.selfClosing || stack.length >= MAX_DEPTH) continue;
		stack.push(token.name);
		out += `<${name}${attrs}>`;
	}
	while (stack.length) out += `</${outputName(stack.pop()!)}>`;
	return { html: out, css: scopedRules(html), pictures };
}

/** The body's `<style>` rules with simple selectors, scoped to the body element. */
function scopedRules(html: string): string {
	const rules: string[] = [];
	for (const rule of readStyleRules(html, MAX_CSS_RULES)) {
		const selectors = rule.selector
			.split(',')
			.map((part) => part.trim())
			.filter(
				(part) =>
					/^(?:\*|[a-z][a-z0-9]{0,15})?(?:\.[\w-]{1,64}){0,8}(?::link|:visited)?$/i.test(part) &&
					part,
			)
			.map((part) => (/^(body|html)$/i.test(part) ? `.${BODY_CLASS}` : `.${BODY_CLASS} ${part}`));
		const declarations = sanitizeStyle(
			[...rule.declarations].map(([name, value]) => `${name}:${value}`).join(';'),
		);
		if (selectors.length && declarations) rules.push(`${selectors.join(', ')} { ${declarations} }`);
	}
	return rules.join('\n');
}
