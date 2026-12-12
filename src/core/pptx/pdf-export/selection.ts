/** Slide indices are zero-based. Ranges are inclusive. */
export type PptxPdfSelection = 'all' | { from: number; to: number } | readonly number[];

const isIndex = (index: number, length: number) =>
	Number.isInteger(index) && index >= 0 && index < length;

export function selectPptxPdfSlides(
	slides: readonly { hidden?: boolean }[],
	selection: PptxPdfSelection = 'all',
	includeHidden = false,
	preserveRepeatedSlides = false,
): number[] {
	const length = slides.length;
	const indices = slides.map((_, index) => index);
	if (selection === 'all')
		return indices.filter((index) => includeHidden || !slides[index]?.hidden);
	if ('from' in selection) {
		if (
			!isIndex(selection.from, length) ||
			!isIndex(selection.to, length) ||
			selection.to < selection.from
		)
			throw new RangeError('The slide range is outside the presentation.');
		return indices
			.slice(selection.from, selection.to + 1)
			.filter((index) => includeHidden || !slides[index]?.hidden);
	}
	if (selection.some((index) => !isIndex(index, length)))
		throw new RangeError('A slide index is outside the presentation.');
	const ordered = preserveRepeatedSlides ? selection : [...new Set(selection)];
	return ordered.filter((index) => includeHidden || !slides[index]?.hidden);
}
