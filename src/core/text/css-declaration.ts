/**
 * Values for a style written as text (a `style` attribute, a `<style>` element, `cssText`).
 * Setting a property through the CSSOM keeps a value inside its property; text does not, so every
 * surface that joins declarations itself builds them with {@link ownDeclarations} or
 * {@link declarationsText}, and asks {@link cssDeclarationValue} for a value it places alone.
 */

const TOKEN = /[;{}"'()[\]\\]|\/\*/gu;
/** An unquoted address that is an id in the same document, up to and with its `)`. */
const OWN_REFERENCE = /#[^\s\p{Cc}"'()[\]{};\\]*\)/uy;
const QUOTE_AFTER_SPACE = /\s*["']/uy;

/** The places of one character in `value`, asked for in rising order: together one read of it. */
function placesOf(value: string, char: string): (from: number) => number {
	let at = -1;
	return (from) => {
		if (at < from) {
			const found = value.indexOf(char, from);
			at = found < 0 ? value.length : found;
		}
		return at;
	};
}

/**
 * `value` when it is the value of one declaration and nothing more, otherwise `undefined`. Every
 * string and bracket in it closes, each bracket with its own kind; outside a string there is no
 * `;`, `{`, `}`, comment or escape; an address in `url()` is quoted, or names an id in the same
 * document. The parsers that read such text (a browser, a framework's own style reader) disagree
 * about everything else, so it is refused rather than interpreted. One pass, whatever the value.
 */
export function cssDeclarationValue(value: string): string | undefined {
	const token = new RegExp(TOKEN);
	const next = new Map<string, (from: number) => number>();
	const place = (char: string, from: number): number => {
		let find = next.get(char);
		if (!find) next.set(char, (find = placesOf(value, char)));
		return find(from);
	};
	const open: string[] = [];
	for (let found = token.exec(value); found; found = token.exec(value)) {
		const text = found[0];
		const after = token.lastIndex;
		if (text === '"' || text === "'") {
			let from = after;
			let end = place(text, from);
			for (let escape = place('\\', from); escape < end; escape = place('\\', from)) {
				from = escape + 2;
				end = place(text, from);
			}
			if (end >= value.length) return undefined;
			for (const line of ['\n', '\r', '\f']) if (place(line, after) < end) return undefined;
			token.lastIndex = end + 1;
		} else if (text === '(') {
			if (value.slice(found.index - 3, found.index).toLowerCase() === 'url') {
				OWN_REFERENCE.lastIndex = QUOTE_AFTER_SPACE.lastIndex = after;
				if (OWN_REFERENCE.test(value)) {
					token.lastIndex = OWN_REFERENCE.lastIndex;
					continue;
				}
				if (!QUOTE_AFTER_SPACE.test(value)) return undefined;
			}
			open.push(')');
		} else if (text === '[') open.push(']');
		else if (text !== open.pop()) return undefined;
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
