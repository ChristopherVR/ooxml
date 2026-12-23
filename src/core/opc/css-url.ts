/**
 * A resource address as CSS carries it. A document, a clipboard and another person in a shared
 * room all hold picture addresses as plain text, and most pictures are painted through CSS
 * (`background-image`, `mask-image`), where that text sits inside `url("...")`. Everything that
 * paints such a picture builds the `url()` here, so the address always stays one address.
 */
import { isAllowedResourceUrl, isObjectUrl } from './safe-resource-url';

/**
 * The characters that end a double-quoted CSS string or read as an escape in one, and what
 * stands for each in a URL. Line breaks end a string, so they are dropped, as a URL parser drops
 * them; a tab may stand in one, and the URL parser drops it there.
 */
const IN_STRING = [
	['"', '%22'],
	['\\', '%5C'],
	['\n', ''],
	['\r', ''],
	['\f', ''],
] as const;

/**
 * `address` as a double-quoted CSS `url()`. For an address the caller has checked, or made
 * itself; {@link cssPictureUrl} also checks where it points.
 *
 * Searched one character at a time, so an embedded picture of many megabytes costs a few passes
 * of `memchr` and no copy.
 */
export function quotedCssUrl(address: string): string {
	let text = address;
	for (const [character, code] of IN_STRING) {
		if (text.includes(character)) text = text.split(character).join(code);
	}
	// oxlint-disable-next-line security/no-raw-css-url -- the characters that end it are gone
	return `url("${text}")`;
}

/**
 * The CSS `url()` that paints the picture at `value`, or `undefined` when `value` is no address of
 * a picture: only a `data:` URL of an image type, an object URL of the page, or an `http(s)`
 * address (which each viewer's linked-content choice withholds before it gets here).
 */
export function cssPictureUrl(value: unknown): string | undefined {
	return isObjectUrl(value) || isAllowedResourceUrl(value, { kind: 'image', web: true })
		? quotedCssUrl(value as string)
		: undefined;
}
