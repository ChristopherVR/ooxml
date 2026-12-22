/** Unicode text elements, with UTF-16 offsets for mapping back to styled runs. */
export const graphemeSegmenter: {
	segment(text: string): Iterable<{ segment: string; index: number }>;
} =
	typeof Intl.Segmenter === 'function'
		? new Intl.Segmenter(undefined, { granularity: 'grapheme' })
		: { segment: segmentWithoutIntl };

// Flags, and a character with its marks, skin tone, tags and what a joiner adds to it.
const CLUSTER =
	/\p{Regional_Indicator}{2}|[^](?:[\p{M}\p{Emoji_Modifier}\u{e0020}-\u{e007f}]|\u200d\p{Extended_Pictographic}?)*/gu;

/** The text elements that matter most, for a browser without `Intl.Segmenter`. */
export function segmentWithoutIntl(text: string): { segment: string; index: number }[] {
	return Array.from(text.matchAll(CLUSTER), (match) => ({
		segment: match[0],
		index: match.index,
	}));
}

export function graphemesOf(text: string): string[] {
	return Array.from(graphemeSegmenter.segment(text), (part) => part.segment);
}
