/**
 * DOM-free reading of the `<style>` blocks and inline `style` attributes of pasted or mailed
 * HTML. Every scan is linear in the input: a style block without braces, or with an unclosed
 * one, costs one pass. Nested blocks (`@media`, `@supports`) are skipped whole, so rules meant
 * for another medium or screen width never apply.
 *
 * First written for Word's clipboard HTML (`docx/clipboard/css.ts`, which re-exports it); the
 * e-mail printer reads newsletters and Outlook messages with it.
 */

/** One flat rule of a style sheet. */
export interface CssRule {
	/** The selector text, white space collapsed (an `@list l0:level1` rule keeps its at-keyword). */
	selector: string;
	declarations: Map<string, string>;
}

/**
 * Splits at `separator` outside quotes, honouring backslash escapes, and with `parens` also
 * outside parentheses.
 */
export function splitOutsideQuotes(value: string, separator: string, parens = false): string[] {
	const parts: string[] = [];
	let quote = '';
	let current = '';
	let depth = 0;
	for (let index = 0; index < value.length; index++) {
		const char = value[index]!;
		if (char === '\\' && index + 1 < value.length) {
			current += char + value[++index];
			continue;
		}
		if (quote) {
			if (char === quote) quote = '';
		} else if (char === '"' || char === "'") quote = char;
		else if (parens && char === '(') depth++;
		else if (parens && char === ')') depth = Math.max(0, depth - 1);
		else if (char === separator && depth === 0) {
			parts.push(current);
			current = '';
			continue;
		}
		current += char;
	}
	parts.push(current);
	return parts;
}

/** `name:value` pairs of an inline `style` (names lower-cased, last declaration wins). */
export function parseDeclarations(style: string | undefined): Map<string, string> {
	const declarations = new Map<string, string>();
	if (!style) return declarations;
	// Word wraps long attributes over lines and quotes font names; neither contains a `;`.
	// A `;` inside parentheses (`url(data:image/png;base64,...)`) belongs to the value.
	for (const part of splitOutsideQuotes(style, ';', true)) {
		const colon = part.indexOf(':');
		if (colon <= 0) continue;
		const name = part.slice(0, colon).trim().toLowerCase();
		const value = part
			.slice(colon + 1)
			.replace(/\s+/g, ' ')
			.trim();
		if (!name) continue;
		// In the order that counts: one repeated later comes after what stands between.
		declarations.delete(name);
		declarations.set(name, value);
	}
	return declarations;
}

/**
 * The flat rules of every `<style>` block in `html`, comments removed, in order. At most
 * `maxRules` rules are read.
 */
export function readStyleRules(html: string, maxRules = Number.POSITIVE_INFINITY): CssRule[] {
	const rules: CssRule[] = [];
	for (const css of styleSheets(html)) {
		if (!readCssRules(css, rules, maxRules)) break;
	}
	return rules;
}

/** Appends the flat rules of `css` to `rules`; false once `maxRules` is reached. */
function readCssRules(css: string, rules: CssRule[], maxRules: number): boolean {
	let at = 0;
	while (at < css.length) {
		if (rules.length >= maxRules) return false;
		const open = css.indexOf('{', at);
		if (open < 0) return true;
		// A stray closing brace ends a prelude: the selector starts after the last one. The backward
		// scan stops at the previous rule's brace, so it only reads this prelude.
		const stray = css.lastIndexOf('}', open);
		if (stray >= at) at = stray + 1;
		at = afterStatements(css, at, open);
		const { close, nested } = blockEnd(css, open);
		if (close < 0) return true;
		const body = css.slice(open + 1, close);
		const selector = css.slice(at, open).replace(/\s+/g, ' ').trim();
		at = close + 1;
		if (!selector || nested) continue;
		rules.push({ selector, declarations: parseDeclarations(body) });
	}
	return true;
}

/** The style sheets of `html`. Comment markers become spaces, so removing one never forms another. */
export const styleSheets = (html: string): string[] =>
	styleBlocks(html).map((block) =>
		stripCssComments(block.split('<!--').join(' ').split('-->').join(' ')),
	);

/** Past the block-less at-rules (`@import url(x);`, `@charset "x";`) that start a prelude. */
function afterStatements(css: string, from: number, open: number): number {
	let start = from;
	for (let index = from; index < open; index++) {
		const char = css[index]!;
		if (index === start && /\s/.test(char)) start++;
		else if (char === ';' && css[start] === '@') start = index + 1;
		else if (css[start] !== '@') break;
	}
	return start;
}

/**
 * The `}` that closes the block opened at `open`, nested blocks included (or -1), and whether
 * the block holds a nested one. Braces in quoted strings do not count; a string ends at its
 * quote, an escape skips one character, and a line break ends an unclosed string, as in CSS.
 */
function blockEnd(css: string, open: number): { close: number; nested: boolean } {
	let depth = 0;
	let nested = false;
	let quote = '';
	for (let index = open; index < css.length; index++) {
		const char = css[index];
		if (char === '\\') index++;
		else if (quote) {
			if (char === quote || char === '\n') quote = '';
		} else if (char === '"' || char === "'") quote = char;
		else if (char === '{') {
			if (++depth > 1) nested = true;
		} else if (char === '}' && --depth === 0) return { close: index, nested };
	}
	return { close: -1, nested };
}

/**
 * The text of every `<style>` element, found with a linear scan (a closing tag may carry
 * whitespace or attributes, `</style >`, and an unclosed block runs to the end).
 */
function styleBlocks(html: string): string[] {
	const lower = html.toLowerCase();
	const blocks: string[] = [];
	let at = lower.indexOf('<style');
	while (at >= 0) {
		const open = lower.indexOf('>', at);
		if (open < 0) break;
		const close = lower.indexOf('</style', open);
		blocks.push(html.slice(open + 1, close < 0 ? html.length : close));
		if (close < 0) break;
		at = lower.indexOf('<style', close + 7);
	}
	return blocks;
}

/** `css` without its comments; an unclosed comment runs to the end. */
function stripCssComments(css: string): string {
	let out = '';
	let at = 0;
	for (let start = css.indexOf('/*'); start >= 0; start = css.indexOf('/*', at)) {
		out += css.slice(at, start);
		const end = css.indexOf('*/', start + 2);
		if (end < 0) return out;
		at = end + 2;
	}
	return out + css.slice(at);
}
