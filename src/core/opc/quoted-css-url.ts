/** An address inside a CSS `url()`, apart from the checks of `css-url`: a font face needs only this. */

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
 * itself; `cssPictureUrl` also checks where it points.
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
