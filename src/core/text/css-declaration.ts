/**
 * Values for a style written as text (a `style` attribute, a `<style>` element, `cssText`).
 * Setting a property through the CSSOM keeps a value inside its property; text does not, so every
 * surface that joins declarations itself builds them with {@link ownDeclarations} or
 * {@link declarationsText}, and asks {@link cssDeclarationValue} for a value it places alone.
 */

const TOKEN = /url\(|[;{}"'()[\]\\]|\/\*/giu;
/** A character that ends an unquoted address. */
const ENDS_REFERENCE = /[\s\p{Cc}"'()[\]{};\\]/u;
const NOT_SPACE = /\S/u;

/** What a string never holds: an escape, a line end or the start of a comment. */
const NOT_IN_STRING = ['\\', '\n', '\r', '\f', '/*'] as const;
const NOT_IN_ADDRESS = [...NOT_IN_STRING, '(', ')'] as const;

/** Far more brackets inside each other, and more strings and brackets, than any style written here. */
const MAX_NESTING = 32;
const MAX_TOKENS = 20_000;

/** The first place from `from` on whose character `pattern` matches, otherwise the end. */
function until(pattern: RegExp, value: string, from: number): number {
	let at = from;
	while (at < value.length && !pattern.test(value[at]!)) at += 1;
	return at;
}

/**
 * `value` when it is the value of one declaration and nothing more, otherwise `undefined`. Every
 * string and bracket in it closes, each bracket with its own kind; outside a string there is no
 * `;`, `{` or `}`; there is no comment, escape or line end inside one. An address in `url()` is
 * quoted, alone and without a bracket, or names an id in the same document. The parsers that read
 * such text (a browser, the style readers of the frameworks) disagree about everything else, so it
 * is refused rather than interpreted. One pass, whatever the value.
 */
export function cssDeclarationValue(value: string): string | undefined {
	const token = new RegExp(TOKEN);
	const places = new Map<string, number>();
	/** The next place of `mark`. Asked for in rising order, so each mark costs one read of `value`. */
	const place = (mark: string, from: number): number => {
		let at = places.get(mark) ?? -1;
		if (at < from) {
			at = value.indexOf(mark, from);
			if (at < 0) at = value.length;
			places.set(mark, at);
		}
		return at;
	};
	/** Past the string whose quote stands before `from`, or -1 when it is no string to keep. */
	const endOfString = (quote: string, from: number, marks: readonly string[]): number => {
		const end = place(quote, from);
		return end >= value.length || marks.some((mark) => place(mark, from) < end) ? -1 : end + 1;
	};
	/** Past the address and the bracket of the `url(` that ends at `from`, or -1. */
	const endOfAddress = (from: number): number => {
		let end = until(NOT_SPACE, value, from);
		const first = value[end];
		if (first === '"' || first === "'") {
			end = endOfString(first, end + 1, NOT_IN_ADDRESS);
			if (end > 0) end = until(NOT_SPACE, value, end);
		} else {
			// Not quoted: only an id in the same document, straight after the bracket.
			end = value[from] === '#' ? until(ENDS_REFERENCE, value, from) : -1;
		}
		return value[end] === ')' ? end + 1 : -1;
	};
	const open: string[] = [];
	let left = MAX_TOKENS;
	for (let found = token.exec(value); found; found = token.exec(value)) {
		const text = found[0];
		const after = token.lastIndex;
		if (--left < 0) return undefined;
		const isAddress = text.length > 2;
		if (isAddress || text === '"' || text === "'") {
			const end = isAddress ? endOfAddress(after) : endOfString(text, after, NOT_IN_STRING);
			if (end < 0) return undefined;
			token.lastIndex = end;
		} else if (text === '(' || text === '[') {
			if (open.length >= MAX_NESTING) return undefined;
			open.push(text === '(' ? ')' : ']');
		} else if (text !== open.pop()) return undefined;
	}
	return open.length === 0 ? value : undefined;
}

/** A style map: property names in camelCase, kebab-case or as custom properties. */
export type StyleDeclarations = Readonly<Record<string, string | number | null | undefined>>;

/** The CSS name of a style map's key: `zIndex` is `z-index`, `WebkitMask` is `-webkit-mask`. */
export function cssPropertyName(key: string): string {
	if (key.startsWith('--')) return key;
	return key.replace(/[A-Z]/gu, (letter) => `-${letter.toLowerCase()}`);
}

/**
 * The declarations of `style` whose value stays inside its own property, as name and value. An
 * empty value, a number that is not finite and a value {@link cssDeclarationValue} refuses are
 * left out, as setting the property through the DOM would leave them out.
 */
export function ownDeclarations(style: StyleDeclarations): Array<[name: string, value: string]> {
	const declarations: Array<[string, string]> = [];
	for (const [key, value] of Object.entries(style)) {
		if (value === undefined || value === null || value === '') continue;
		if (typeof value === 'number' && !Number.isFinite(value)) continue;
		const text = cssDeclarationValue(String(value));
		if (text !== undefined) declarations.push([cssPropertyName(key), text]);
	}
	return declarations;
}

/** {@link ownDeclarations} as the text of a `style` attribute: `name:value;name:value`. */
export function declarationsText(style: StyleDeclarations): string {
	return ownDeclarations(style)
		.map(([name, value]) => `${name}:${value}`)
		.join(';');
}
