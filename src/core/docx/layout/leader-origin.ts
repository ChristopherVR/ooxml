/** Where the leader grid of a text box is anchored (see `tabLeaderRun`). DOM-free. */

/**
 * The left edge `tabLeaderRun` is given for a text box whose text runs down (`rotation` 90) or up
 * (270) the page: Word keeps its leader cells on the page's grid along the line, so measured from
 * the page's top (a line that runs up has its cells measured the other way, from the line's end).
 * `frameXPx`/`frameYPx` is the frame's top-left on the page and `lengthPx` the line's length.
 */
export function leaderOriginPx(
	rotation: 90 | 270 | undefined,
	frameXPx: number,
	frameYPx: number,
	lengthPx: number,
): number {
	return rotation === 90 ? frameYPx : rotation === 270 ? -(frameYPx + lengthPx) : frameXPx;
}
