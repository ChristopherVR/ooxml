/**
 * Words of a text, in lower case and without punctuation, so that what is said compares with what
 * is written.
 *
 * @module speech/words
 */

/** Longest text split into words at once; more than anyone says in one breath. */
const MAX_TEXT = 100_000;

export type SplitWords = (text: string) => string[];

/** A splitter for one language. Languages without spaces need the browser's own word breaks. */
export function wordSplitter(language: string): SplitWords {
	let segmenter: Intl.Segmenter | undefined;
	try {
		segmenter = new Intl.Segmenter(language, { granularity: 'word' });
	} catch {
		// No such language, or an old browser: words between spaces will do.
	}
	return (text) => {
		const clean = text.slice(0, MAX_TEXT).normalize('NFC').replaceAll('\u2019', "'").toLowerCase();
		if (!segmenter) return clean.match(/[\p{L}\p{N}]+(?:['-][\p{L}\p{N}]+)*/gu) ?? [];
		const words: string[] = [];
		for (const { segment, isWordLike } of segmenter.segment(clean))
			if (isWordLike) words.push(segment);
		return words;
	};
}

/** Where `phrase` starts in `words`, every place. */
export function placesOf(words: readonly string[], phrase: readonly string[]): number[] {
	const places: number[] = [];
	if (phrase.length === 0) return places;
	for (let start = 0; start + phrase.length <= words.length; start += 1) {
		if (phrase.every((word, index) => words[start + index] === word)) places.push(start);
	}
	return places;
}
