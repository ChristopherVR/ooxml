/**
 * XML predefined-entity + numeric-character-reference decoding for parsed text.
 *
 * The OOXML parser runs with fast-xml-parser `processEntities: false` as a
 * security hardening (PPTX never uses DOCTYPE / DTD entity definitions, so
 * disabling entity processing removes the billion-laughs / external-entity
 * attack surface). The side effect is that the five predefined XML entities and
 * numeric character references in element text are left ENCODED in the parsed
 * model, e.g. `<a:t>Tom &amp; Jerry</a:t>` parses to the literal string
 * `"Tom &amp; Jerry"`, which then renders as `Tom &amp; Jerry` instead of
 * `Tom & Jerry`, and double-encodes to `&amp;amp;` on save.
 *
 * This helper decodes only the five predefined entities and numeric references
 * (which cannot trigger entity expansion, so the security guarantee is kept). It
 * is wired into the parser's `tagValueProcessor` so text nodes hold their real
 * characters; the builder then re-encodes them symmetrically on save, fixing
 * both the display and the round-trip.
 *
 * @module utils/xml-entities
 */

import { stripNonXml } from '../../../xml/xml-chars';

const NUMERIC_HEX = /&#x(?<hex>[0-9a-fA-F]+);/gu;
const NUMERIC_DEC = /&#(?<dec>\d+);/gu;

/**
 * Decode the five predefined XML entities (`&lt; &gt; &quot; &apos; &amp;`) and
 * decimal / hexadecimal numeric character references in `value`. Non-string
 * input and strings without an `&` are returned unchanged (fast path).
 *
 * `&amp;` is decoded LAST so an already-escaped sequence such as `&amp;lt;`
 * decodes to the literal text `&lt;` rather than to `<`.
 */
export function decodeXmlEntities(value: string): string;
export function decodeXmlEntities(value: unknown): unknown;
export function decodeXmlEntities(value: unknown): unknown {
	if (typeof value !== 'string' || !value.includes('&')) {
		return value;
	}
	return value
		.replace(NUMERIC_HEX, (_match, hex: string) => codePointToString(parseInt(hex, 16)))
		.replace(NUMERIC_DEC, (_match, dec: string) => codePointToString(parseInt(dec, 10)))
		.replace(/&lt;/gu, '<')
		.replace(/&gt;/gu, '>')
		.replace(/&quot;/gu, '"')
		.replace(/&apos;/gu, "'")
		.replace(/&amp;/gu, '&');
}

/**
 * Encode `value` for use as ELEMENT TEXT.
 *
 * This reproduces fast-xml-parser's own default `entities` list (`&` first, then
 * `>`, `<`, `'`, `"`) so switching the builder to `processEntities: false` is
 * byte-for-byte neutral for text nodes, and adds `\r`. A literal carriage return
 * in content is destroyed by XML line-ending normalisation (the reader rewrites
 * `\r\n` and `\r` to `\n` before parsing), so it is the one character that has
 * to be written as a numeric reference to survive a round trip.
 */
const NEEDS_TEXT_ENCODE = /[&><'"\r]/;
const TEXT_ENCODE_RE = /[&><'"\r]/g;
const TEXT_ENCODE_MAP: Readonly<Record<string, string>> = {
	'&': '&amp;',
	'>': '&gt;',
	'<': '&lt;',
	"'": '&apos;',
	'"': '&quot;',
	'\r': '&#xD;',
};

export function encodeXmlTextValue(text: string): string {
	// A character XML 1.0 cannot carry (typed in, or a `&#1;` reference of a source part decoded
	// into the model) is dropped, as PowerPoint does in DrawingML text; kept, the part is unreadable.
	const value = stripNonXml(text);
	if (!NEEDS_TEXT_ENCODE.test(value)) {
		return value;
	}
	return value.replace(TEXT_ENCODE_RE, (ch) => TEXT_ENCODE_MAP[ch] ?? ch);
}

/**
 * Encode `value` for use as an ATTRIBUTE value.
 *
 * `"` and `'` are deliberately NOT handled here: fast-xml-parser escapes the
 * quote delimiters itself, unconditionally, immediately after this processor
 * runs, so doing it twice would emit `&amp;quot;`.
 *
 * Tab, line feed and carriage return MUST be numeric references. XML attribute
 * -value normalisation (spec 3.3.3) replaces every literal whitespace character
 * in an attribute with a space on read-back, so writing a raw `\n` inside
 * `descr="…"` silently turns the alt text's line breaks into spaces. Only the
 * `&#xA;` form survives.
 */
const NEEDS_ATTR_ENCODE = /[&><\r\n\t]/;
const ATTR_ENCODE_RE = /[&><\r\n\t]/g;
const ATTR_ENCODE_MAP: Readonly<Record<string, string>> = {
	'&': '&amp;',
	'>': '&gt;',
	'<': '&lt;',
	'\r': '&#xD;',
	'\n': '&#xA;',
	'\t': '&#x9;',
};

export function encodeXmlAttributeValue(text: string): string {
	const value = stripNonXml(text);
	if (!NEEDS_ATTR_ENCODE.test(value)) {
		return value;
	}
	return value.replace(ATTR_ENCODE_RE, (ch) => ATTR_ENCODE_MAP[ch] ?? ch);
}

/** Convert a code point to a string, leaving out-of-range values untouched. */
function codePointToString(codePoint: number): string {
	if (!Number.isFinite(codePoint) || codePoint < 0 || codePoint > 0x10ffff) {
		return '';
	}
	try {
		return String.fromCodePoint(codePoint);
	} catch {
		return '';
	}
}
