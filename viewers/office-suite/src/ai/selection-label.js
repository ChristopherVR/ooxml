const plural = (n, word) => `${n} ${word}${n === 1 ? '' : 's'}`;

/** A short name for a selection: the words, the cells, the slide or the shapes. */
export function selectionLabel(selection) {
	if (selection.text) {
		const text = selection.text.replace(/\s+/gu, ' ').trim();
		return `“${text.length > 40 ? `${text.slice(0, 40).trimEnd()}…` : text}”`;
	}
	if (selection.range)
		return `${selection.sheet}!${selection.range.length > 40 ? `${selection.range.slice(0, 40)}…` : selection.range}`;
	if (selection.slideIndex !== undefined) {
		const slide = `Slide ${selection.slideIndex + 1}`;
		const count = selection.elementIds?.length;
		return count ? `${slide}: ${plural(count, 'object')}` : slide;
	}
	return plural(selection.shapeIds.length, 'shape');
}
