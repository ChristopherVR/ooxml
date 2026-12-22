/**
 * The one reading of `PptxHandlerLoadOptions.slideIndices`.
 *
 * @module slide-selection
 */

/**
 * The zero-based `p:sldIdLst` positions a load with `slideIndices` parses: each index that names
 * a slide of the deck, once, in deck order. Anything else (negative, fractional, past the last
 * slide) selects nothing, so slide 0 of an empty deck yields no slides.
 */
export function selectSlidePositions(
	slideIndices: readonly number[],
	slideCount: number,
): number[] {
	return [...new Set(slideIndices)]
		.filter((index) => Number.isInteger(index) && index >= 0 && index < slideCount)
		.sort((a, b) => a - b);
}

/**
 * The error every writer of a whole presentation (save, JSON, PDF, Markdown, SVG) throws for a
 * load with `slideIndices`, which holds only some of the deck's slides: writing it would drop the
 * other slides, or number and link the selected ones by their position in `slides` rather than
 * in the deck. `action` completes "Load it without slideIndices to ... it".
 */
export function selectedSlidesError(action: string): Error {
	return new Error(
		'This presentation was loaded with slideIndices, so it holds only some of its slides. ' +
			`Load it without slideIndices to ${action} it.`,
	);
}

/**
 * The error a whole-deck writer throws while `load()` is still parsing, or after it failed: the
 * handler then holds only the slides read so far.
 */
export function unfinishedLoadError(action: string): Error {
	return new Error(
		`This presentation has not finished loading, so it cannot ${action}. ` +
			'Wait for load() to resolve.',
	);
}

/**
 * Throws {@link selectedSlidesError} when `data` came from a load with `slideIndices`, which is
 * what `PptxData.totalSlideCount` marks (only such a load sets it).
 */
export function assertWholePresentation(
	data: { readonly totalSlideCount?: number | undefined },
	action: string,
): void {
	if (data.totalSlideCount !== undefined) throw selectedSlidesError(action);
}
