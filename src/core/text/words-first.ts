/**
 * words-first.ts: the changes between two texts with as many words as possible staying, and only
 * then spaces and signs: a space is no reason to take a word for a new one. For texts that several
 * people write at once, where a word taken for a new one is there twice in the end.
 */
import { diffText, type TextChange } from './text-diff';
import { diffWords, type WordChange, wordsOf, wordUnits } from './words';

const READABLE = /[\p{L}\p{N}]/u;

/** A text as its units, and one character for each. */
interface CodedUnits {
	code: string;
	text: string;
}

function byWordsFirst(from: CodedUnits, to: CodedUnits, maxEdits?: number): TextChange[] {
	const placesOf = ({ text }: CodedUnits): number[] =>
		wordUnits(text).flatMap((unit, at) => (READABLE.test(unit) ? at : []));
	const [words, toWords] = [placesOf(from), placesOf(to)];
	const read = ({ code }: CodedUnits, places: readonly number[]): string =>
		places.map((at) => code[at]).join('');
	const changes: TextChange[] = [];
	let [start, toStart] = [0, 0];
	const compare = (end: number, toEnd: number): void => {
		const [old, next] = [from.code.slice(start, end), to.code.slice(toStart, toEnd)];
		for (const change of old === next ? [] : diffText(old, next, maxEdits)) {
			changes.push({
				fromStart: change.fromStart + start,
				fromEnd: change.fromEnd + start,
				toStart: change.toStart + toStart,
				toEnd: change.toEnd + toStart,
			});
		}
	};
	let [word, toWord] = [0, 0];
	const keepUntil = (end: number): void => {
		for (; word < end; word++, toWord++) {
			compare(words[word]!, toWords[toWord]!);
			[start, toStart] = [words[word]! + 1, toWords[toWord]! + 1];
		}
	};
	for (const change of diffText(read(from, words), read(to, toWords), maxEdits)) {
		keepUntil(change.fromStart);
		[word, toWord] = [change.fromEnd, change.toEnd];
	}
	keepUntil(words.length);
	compare(from.code.length, to.code.length);
	return changes;
}

/** `diffWords`, by words first. */
export const diffWordsFirst = (
	base: string,
	next: string,
	maxEdits?: number,
	same?: (a: number, b: number) => boolean,
): WordChange[] =>
	diffWords(base, next, maxEdits, same, (from, to) =>
		byWordsFirst({ code: from, text: base }, { code: to, text: next }, maxEdits),
	);

/**
 * Where one word became another one: what is before it, the word, and what is after it, each as
 * a change by itself. Nothing when there are more words, or none, on either side.
 */
export function wordParts(was: string, now: string): TextChange[] {
	const [[word, ...others], [next, ...more]] = [wordsOf(was), wordsOf(now)];
	if (!word || !next || others.length + more.length > 0) {
		return [];
	}
	const [at, to] = [was.indexOf(word), now.indexOf(next)];
	const [end, toEnd] = [at + word.length, to + next.length];
	return [
		{ fromStart: 0, fromEnd: at, toStart: 0, toEnd: to },
		{ fromStart: at, fromEnd: end, toStart: to, toEnd },
		{ fromStart: end, fromEnd: was.length, toStart: toEnd, toEnd: now.length },
	];
}
