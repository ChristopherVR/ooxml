/**
 * Bounded, DOM-free HTML lexing for clipboard markup (`text/html`, the Windows `HTML Format`
 * (CF_HTML) payload). Nothing here executes or resolves anything: script and style content is
 * skipped as raw text, entities are decoded only to valid code points, and every scan is linear.
 *
 * The entity and attribute helpers and the CSS ones of `css-values.ts` were first written for
 * Excel's table paste (`xlsx/edit/clipboard-html-parse.ts`), which now imports them from here.
 */
export { parseCssColorHex, parseCssDeclarations } from './css-values';

const ENTITIES: Record<string, string> = {
	amp: '&',
	lt: '<',
	gt: '>',
	quot: '"',
	apos: "'",
	nbsp: '\u00a0',
	ensp: '\u2002',
	emsp: '\u2003',
	thinsp: '\u2009',
	ndash: '\u2013',
	mdash: '\u2014',
	lsquo: '\u2018',
	rsquo: '\u2019',
	ldquo: '\u201c',
	rdquo: '\u201d',
	bull: '\u2022',
	hellip: '\u2026',
	copy: '\u00a9',
	reg: '\u00ae',
	trade: '\u2122',
	euro: '\u20ac',
};

/** A numeric reference as text, or U+FFFD for NUL, surrogates and values past U+10FFFF. */
function codePoint(value: number): string {
	if (!Number.isFinite(value) || value <= 0 || value > 0x10ffff) return '\ufffd';
	if (value >= 0xd800 && value <= 0xdfff) return '\ufffd';
	return String.fromCodePoint(value);
}

/** Decodes `&name;`, `&#n;` and `&#xh;` references; unknown names are left as written. */
export function decodeHtmlEntities(text: string): string {
	return text.replace(/&(#x[0-9a-f]{1,8}|#\d{1,10}|[a-z]{1,10});/gi, (whole, name: string) => {
		if (name[1] === 'x' || name[1] === 'X') return codePoint(parseInt(name.slice(2), 16));
		if (name.startsWith('#')) return codePoint(Number(name.slice(1)));
		// Own entity names only, so `&constructor;` stays as written.
		const key = name.toLowerCase();
		return (Object.hasOwn(ENTITIES, key) ? ENTITIES[key] : undefined) ?? whole;
	});
}

/** The attributes of a start tag's inside (`a href="x" title='y'`), names lower-cased. */
export function parseHtmlAttributes(text: string): Map<string, string> {
	const attrs = new Map<string, string>();
	for (const m of text.matchAll(
		/([\w:-]{1,64})\s{0,16}=\s{0,16}(?:"([^"]*)"|'([^']*)'|([^\s>]+))/g,
	))
		attrs.set((m[1] ?? '').toLowerCase(), decodeHtmlEntities(m[2] ?? m[3] ?? m[4] ?? ''));
	return attrs;
}

/** One lexical item of clipboard HTML. */
export type HtmlToken =
	| {
			kind: 'open';
			name: string;
			attrs: Map<string, string>;
			selfClosing: boolean;
			/** The whole element as written: an `<svg>` or `<math>` that `HtmlTokenOptions` asks for. */
			markup?: string;
	  }
	| { kind: 'close'; name: string }
	| { kind: 'text'; text: string }
	/** Word's `<![if !supportLists]>` (true) and `<![endif]>` (false) conditional markers. */
	| { kind: 'conditional'; open: boolean; supportLists: boolean };

export interface HtmlTokenOptions {
	/** Read the content of `<noscript>` as markup, for a reader that never runs scripts. */
	noscript?: boolean;
	/** Return an `<svg>` element as one self-closing `open` token with its `markup`. */
	svg?: boolean;
	/**
	 * Return a `<math>` element as one self-closing `open` token with its `markup`, also one with a
	 * namespace prefix (`<mml:math>`), which is named `math` too.
	 */
	math?: boolean;
}

const MAX_TAG_LENGTH = 8192;

/** Elements whose content is never markup and never pasted text. */
const RAW_TEXT = new Set([
	'script',
	'style',
	'textarea',
	'title',
	'xmp',
	'noscript',
	'template',
	'head',
	'xml',
	'svg',
	'math',
	'iframe',
	'object',
	'canvas',
	'select',
]);

/** The fragment of a CF_HTML or browser payload between its `StartFragment` / `EndFragment`. */
export function htmlClipboardFragment(html: string): string {
	const start = html.indexOf('<!--StartFragment-->');
	const end = html.indexOf('<!--EndFragment-->', start < 0 ? 0 : start);
	if (start >= 0 && end > start) return html.slice(start + '<!--StartFragment-->'.length, end);
	// A CF_HTML header without fragment comments still starts with `Version:` lines.
	const first = html.indexOf('<');
	return first > 0 && /^Version:\d/.test(html) ? html.slice(first) : html;
}

/**
 * Index of the `>` closing a tag opened at `from`, honouring quoted attribute values: -1 when none
 * does, -2 when the tag goes on past `limit`.
 */
function tagEnd(
	html: string,
	from: number,
	picture = false,
	limit = from + MAX_TAG_LENGTH,
): number {
	let quote = '';
	limit = Math.min(html.length, limit);
	for (let i = from; i < limit; i++) {
		const ch = html[i];
		if (quote) {
			if (ch === quote) quote = '';
		} else if (ch === '"' || ch === "'") {
			quote = ch;
			// Charge a single quoted inline raster separately. Only skip base64,
			// so an unterminated attribute cannot consume another opening tag.
			if (!picture) continue;
			const prefix = /^data:image\/(?:png|jpeg);base64,/i.exec(html.slice(i + 1, i + 25));
			if (!prefix) continue;
			picture = false;
			const start = i + 1 + prefix[0].length;
			let end = start;
			while (end < html.length && /[a-zA-Z0-9+/= \t\r\n]/.test(html[end]!)) {
				if (end - start >= 48 * 1024 * 1024) throw new RangeError('Inline picture is too large.');
				end++;
			}
			limit = Math.min(html.length, limit + end - start);
			i = end - 1;
		} else if (ch === '>') return i;
		else if (ch === '<') return -1;
	}
	return limit < html.length ? -2 : -1;
}

const WHOLE_ELEMENTS = {
	svg: /<(\/?)svg(?=[\s/>])/gi,
	math: /<(\/?)(?:[a-z][\w-]{0,31}:)?math(?=[\s/>])/gi,
};

/**
 * The index after the end tag that closes the `<svg>` or `<math>` whose content starts at `from`,
 * nested ones counted, or -1 when it is never closed. Linear: each tag is looked at once.
 */
function elementEnd(html: string, from: number, name: keyof typeof WHOLE_ELEMENTS): number {
	const tags = WHOLE_ELEMENTS[name];
	tags.lastIndex = from;
	let depth = 1;
	for (let tag = tags.exec(html); tag; tag = tags.exec(html)) {
		const end = tagEnd(html, tag.index + 1);
		if (end < 0) continue;
		if (tag[1]) depth--;
		else if (html[end - 1] !== '/') depth++;
		if (!depth) return end + 1;
	}
	return -1;
}

/**
 * Splits HTML into tokens in one pass. Comments, doctypes and processing instructions are
 * dropped, raw-text elements (`script`, `style`...) are skipped with their content, and a `<`
 * that does not start a tag stays text. A tag too long to read (a picture written into its address)
 * is one without attributes, never text. At most `maxTokens` tokens are produced; the rest of the
 * input is then returned as one text token with its tags removed.
 */
export function tokenizeHtml(
	html: string,
	maxTokens = Number.POSITIVE_INFINITY,
	options: HtmlTokenOptions = {},
): HtmlToken[] {
	const tokens: HtmlToken[] = [];
	let text = '';
	const flush = (): void => {
		if (text) tokens.push({ kind: 'text', text: decodeHtmlEntities(text) });
		text = '';
	};
	/** Cleared once an element is never closed, so a flood of them costs one scan. */
	const nested = { svg: true, math: true };
	/** Long tags that may turn out never to close, each read to the end at most. */
	let unclosed = 8;
	let i = 0;
	while (i < html.length) {
		if (tokens.length >= maxTokens) {
			text += textWithoutTags(html.slice(i));
			break;
		}
		const lt = html.indexOf('<', i);
		if (lt < 0) {
			text += html.slice(i);
			break;
		}
		text += html.slice(i, lt);
		i = lt;
		if (html.startsWith('<!--', i)) {
			const close = html.indexOf('-->', i + 4);
			i = close < 0 ? html.length : close + 3;
			continue;
		}
		if (html.startsWith('<![', i)) {
			const close = html.indexOf(']>', i + 3);
			const body = html.slice(i + 3, close < 0 ? html.length : close).toLowerCase();
			flush();
			if (/^\s*if\b/.test(body))
				tokens.push({
					kind: 'conditional',
					open: true,
					supportLists: body.includes('supportlists'),
				});
			else if (/^\s*endif\b/.test(body))
				tokens.push({ kind: 'conditional', open: false, supportLists: false });
			i = close < 0 ? html.length : close + 2;
			continue;
		}
		const next = html[i + 1] ?? '';
		if (next === '!' || next === '?') {
			const close = html.indexOf('>', i + 2);
			i = close < 0 ? html.length : close + 1;
			continue;
		}
		const closing = next === '/';
		let name = /^[a-zA-Z][\w:-]{0,63}/
			.exec(html.slice(i + (closing ? 2 : 1), i + 70))?.[0]
			.toLowerCase();
		const { length } = name ?? '';
		if (options.math && name?.endsWith(':math')) name = 'math';
		let end = name ? tagEnd(html, i + 1, !closing && name === 'img') : -1;
		const long = end === -2;
		if (long && unclosed && (end = tagEnd(html, i + 1, false, html.length)) < 0) unclosed--;
		if (!name || end < 0) {
			text += '<';
			i += 1;
			continue;
		}
		flush();
		if (closing) {
			tokens.push({ kind: 'close', name });
			i = end + 1;
			continue;
		}
		const inner = html.slice(i + 1 + length, end);
		const selfClosing = inner.trimEnd().endsWith('/');
		const attrs = parseHtmlAttributes(long ? '' : inner);
		const token: HtmlToken = { kind: 'open', name, attrs, selfClosing };
		i = end + 1;
		if ((name === 'svg' || name === 'math') && options[name]) {
			let after = selfClosing ? i : nested[name] ? elementEnd(html, i, name) : -1;
			if (after < 0) {
				nested[name] = false;
				const close = html
					.slice(i)
					.search(name === 'svg' ? /<\/svg[\s>]/i : /<\/(?:[a-z][\w-]{0,31}:)?math[\s>]/i);
				after = close < 0 ? -1 : html.indexOf('>', i + close) + 1 || -1;
			}
			if (after >= 0) {
				tokens.push({ ...token, selfClosing: true, markup: html.slice(lt, after) });
				i = after;
				continue;
			}
		}
		if (RAW_TEXT.has(name) && !(options.noscript && name === 'noscript')) {
			// Counted as a token so a flood of empty raw elements still meets the cap.
			tokens.push({ kind: 'text', text: '' });
			if (selfClosing) continue;
			const close = html.slice(i).search(new RegExp(`</${name}`, 'i'));
			const after = close < 0 ? -1 : html.indexOf('>', i + close);
			i = after < 0 ? html.length : after + 1;
			continue;
		}
		tokens.push(token);
	}
	flush();
	return tokens;
}

/**
 * `html` with every complete tag (`<` up to the next `>`) removed, in one linear pass; a `<`
 * with no closing `>` stays as text.
 */
function textWithoutTags(html: string): string {
	let out = '';
	let at = 0;
	for (let lt = html.indexOf('<'); lt >= 0; lt = html.indexOf('<', at)) {
		const gt = html.indexOf('>', lt + 1);
		if (gt < 0) break;
		const inner = html.indexOf('<', lt + 1);
		// `a < b <i>`: the first `<` opens no tag, so it stays text.
		if (inner >= 0 && inner < gt) {
			out += html.slice(at, inner);
			at = inner;
			continue;
		}
		out += html.slice(at, lt);
		at = gt + 1;
	}
	return out + html.slice(at);
}
