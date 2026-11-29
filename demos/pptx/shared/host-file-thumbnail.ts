/**
 * The file-thumbnail example of the building-blocks page (`?blocks=1`): with
 * `&fileThumbnail=N`, each demo also draws slide N (zero-based) of the deck it
 * opened the way a host's file card would, from the file's bytes through the
 * binding's `loadSlideThumbnail` and its `SlideThumbnail`, beside the slides
 * pane that draws the same slide from the opened deck. Every demo uses these
 * names, so one browser spec drives all five.
 */

/** The slide the file card draws, or `undefined` when the page did not ask for one. */
export function hostFileThumbnailSlide(): number | undefined {
	const value = new URLSearchParams(location.search).get('fileThumbnail');
	return value === null ? undefined : Number(value);
}

/** Accessible name of the file card. */
export const HOST_FILE_THUMBNAIL_LABEL = 'File thumbnail';

/** The card: as wide as the slides pane, so both draw the slide at one size. */
export const HOST_FILE_THUMBNAIL_STYLE: Readonly<Record<string, string>> = {
	flex: 'none',
	width: '200px',
	margin: '0',
	padding: '8px',
	boxSizing: 'border-box',
};
