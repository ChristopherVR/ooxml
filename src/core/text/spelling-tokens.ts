// Word tokens for spell checking, shared by every product: no dictionary here.

export interface SpellingToken {
	word: string;
	/** Offset of the word in the cell's text. */
	start: number;
}

const WORD = /[\p{L}\p{M}][\p{L}\p{M}\p{N}'’]*/gu;
/** A whitespace-delimited chunk that is a link or an address: none of its parts are words. */
const NOT_PROSE = /^(https?:\/\/|www\.|mailto:)|@/iu;

/** The words of `text` worth checking: letters only, two or more, no links or addresses. */
export function spellingTokens(text: string): SpellingToken[] {
	const out: SpellingToken[] = [];
	for (const chunk of text.matchAll(/\S+/gu)) {
		if (NOT_PROSE.test(chunk[0])) continue;
		for (const match of chunk[0].matchAll(WORD)) {
			const word = match[0].replace(/['’]+$/u, '');
			if (word.length >= 2 && !/^\p{Lu}+$/u.test(word))
				out.push({ word, start: chunk.index + match.index });
		}
	}
	return out;
}

/** `text` with the word at `start` (as long as `word`) replaced. */
export function replaceWordAt(text: string, start: number, word: string, to: string): string {
	return text.slice(0, start) + to + text.slice(start + word.length);
}
