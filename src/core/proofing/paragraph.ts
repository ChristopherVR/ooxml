// A paragraph as the checker reads it: one text, cut into passages of one language, and the way
// back from a character of that text to the editor's own positions.
import type { ProofingPassage } from '../embedding/proofing';

/** A stretch of a paragraph with one language. Text left out of the check is left out here too. */
export interface ProofingStretch {
	readonly text: string;
	/** Where its first character stands, in the editor's positions (one for each character). */
	readonly at: number;
	/** BCP 47; the document's proofing language when unset. */
	readonly language?: string | undefined;
	/**
	 * Not text to check (a picture, a field, Do not check spelling or grammar). One U+FFFC stands
	 * for it, so that its text goes nowhere.
	 */
	readonly skip?: boolean | undefined;
}

export interface ProofingParagraph {
	/** Names the paragraph while its text changes. */
	readonly id: string;
	readonly stretches: readonly ProofingStretch[];
}

export interface PassagePart extends ProofingPassage {
	/** Where the passage starts in the paragraph's text. */
	readonly start: number;
}

export interface ReadParagraph {
	readonly text: string;
	readonly passages: readonly PassagePart[];
	/** The editor's position of the character `index`. */
	place(index: number): number;
	/** The characters the editor's position `at` stands before, or right after. */
	indexes(at: number): number[];
}

export const NOT_CHECKED = '\uFFFC';
/** Word's and HTML's ways to say that a text is in no language. */
const NO_LANGUAGE = new Set(['x-none', 'zxx', 'none']);

export function readParagraph(paragraph: ProofingParagraph, language: string): ReadParagraph {
	let text = '';
	const places: { start: number; at: number; length: number }[] = [];
	const passages: { text: string; language: string; start: number }[] = [];
	for (const stretch of paragraph.stretches) {
		const own = stretch.language || language;
		const skip = stretch.skip || NO_LANGUAGE.has(own.toLowerCase());
		const part = skip ? NOT_CHECKED : stretch.text;
		if (!part) continue;
		places.push({ start: text.length, at: stretch.at, length: part.length });
		const last = passages.at(-1);
		// A space or a full stop in another language does not cut a sentence in two.
		if (last && (skip || last.language === own || !/[\p{L}\p{N}]/u.test(part))) last.text += part;
		else passages.push({ text: part, language: own, start: text.length });
		text += part;
	}
	return {
		text,
		passages,
		place(index) {
			let found = places[0];
			for (const place of places) {
				if (place.start > index) break;
				found = place;
			}
			return found ? found.at + index - found.start : index;
		},
		indexes: (position) =>
			places
				.filter(({ at, length }) => at <= position && position <= at + length)
				.map(({ start, at }) => start + position - at),
	};
}
