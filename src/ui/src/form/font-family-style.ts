/**
 * The `style` text that shows a font name in its own face in a list. The name may come from the
 * document (a font a deck or document uses), so it must stay one `font-family` value: a name such
 * as `Arial;background:url(...)` must not add a declaration.
 */

// A plain list as the browser serialises one: words, digits, spaces, commas, dots, hyphens, quotes.
const PLAIN_LIST = /^[\w ,.\-"']+$/u;
// Quote, backslash, angle bracket and control characters would end a quoted name or its element.
const STRING_BREAKERS = /["\\<>\u0000-\u001f\u007f\u2028\u2029]/gu;

/** `font-family:...` for `family`, or `undefined` when nothing usable is left of it. */
export function fontFamilyStyle(family: string | undefined): string | undefined {
	const trimmed = family?.trim();
	if (!trimmed) return undefined;
	if (PLAIN_LIST.test(trimmed)) return `font-family:${trimmed}`;
	const cleaned = trimmed.replace(STRING_BREAKERS, '');
	return cleaned ? `font-family:"${cleaned}"` : undefined;
}
