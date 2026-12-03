/**
 * Values a deck supplies (a font name, a colour) that the notes print document writes into its
 * `<style>` block. A font name is quoted so `;`, `}` and `url(` stay inside the string; a colour
 * must be a plain CSS colour. Anything else is dropped, never escaped into the rule.
 */

const PLAIN_FAMILY = /^[a-z][\w -]{0,99}$/iu;
// Quote, backslash, line breaks (which end a CSS string), angle brackets (`</style>`) and controls.
const STRING_BREAKERS = /["\\<>\u0000-\u001f\u007f\u2028\u2029]/gu;

/**
 * A CSS font name: a plain name (letters, digits, spaces, hyphens) as it is, any other name in
 * quotes with nothing left in it that could leave the string.
 */
export function quotedFontName(name: string): string | undefined {
	const trimmed = name.trim();
	if (PLAIN_FAMILY.test(trimmed)) return trimmed;
	const cleaned = trimmed.replace(STRING_BREAKERS, '');
	return cleaned ? `"${cleaned}"` : undefined;
}

const PLAIN_COLOR =
	/^(?:#[0-9a-f]{3,8}|[a-z]{3,30}|rgba?\([\d\s.,%/]{1,60}\)|hsla?\([\d\s.,%/a-z]{1,60}\))$/iu;

/** The colour when it is a hex, named, `rgb()` or `hsl()` colour; otherwise `undefined`. */
export function plainCssColor(value: string): string | undefined {
	const trimmed = value.trim();
	return PLAIN_COLOR.test(trimmed) ? trimmed : undefined;
}
