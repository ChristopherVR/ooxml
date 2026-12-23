/** An address inside a CSS `url()`, apart from the checks of `css-url`: a font face needs only this. */

/**
 * What ends a double-quoted CSS string or reads as an escape in one, and what stands for each in a
 * URL. Line breaks end a string, so they are dropped, as a URL parser drops them; a tab may stand
 * in one, and the URL parser drops it there. Brackets and the start of a comment mean nothing in a
 * string to a browser, but the style readers of some frameworks look for them there.
 */
const IN_STRING = [
	['"', '%22'],
	['\\', '%5C'],
	['\n', ''],
	['\r', ''],
	['\f', ''],
	['(', '%28'],
	[')', '%29'],
	['/*', '/%2A'],
] as const;

/**
 * `address` as a double-quoted CSS `url()`. For an address the caller has checked, or made
 * itself; `cssPictureUrl` also checks where it points.
 *
 * Searched one mark at a time, so an embedded picture of many megabytes costs a few passes of
 * `memchr` and no copy.
 */
export function quotedCssUrl(address: string): string {
	let text = address;
	for (const [mark, code] of IN_STRING) {
		if (text.includes(mark)) text = text.split(mark).join(code);
	}
	// oxlint-disable-next-line security/no-raw-css-url -- the characters that end it are gone
	return `url("${text}")`;
}

/** The CSS `url()` of a picture this library drew itself as SVG markup. */
export const cssDrawingUrl = (svg: string): string =>
	quotedCssUrl(`data:image/svg+xml,${encodeURIComponent(svg)}`);
