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

/**
 * A changed word and another one put in or taken out beside it as one change: that a space between
 * two words is still there does not say which of them the old word became.
 */
function withNeighbours(base: string, edits: readonly WordChange[]): WordChange[] {
	const joined: WordChange[] = [];
	const count = (edit: WordChange): [number, number] => [
		wordsOf(base.slice(edit.start, edit.end)).length,
		wordsOf(edit.text).length,
	];
	for (const edit of edits) {
		const last = joined.at(-1);
		const between = last && base.slice(last.end, edit.start);
		if (last && between && /^[^\S\n]+$/u.test(between)) {
			const [[was, now], [old, next]] = [count(last), count(edit)];
			const [before, after] = [was + old, now + next];
			if (Math.min(before, after) === 1 && before !== after && was + now > 0 && old + next > 0) {
				joined[joined.length - 1] = {
					...last,
					end: edit.end,
					text: last.text + between + edit.text,
				};
				continue;
			}
		}
		joined.push(edit);
	}
	return joined;
}

/**
 * Text put in beside spaces that are still there puts in only that: the spaces are one unit with
 * more of them, and would count as changed, so that what somebody else writes there is another
 * version of them and not text of its own.
 */
function withoutKeptSpaces(base: string, edit: WordChange): WordChange {
	const old = base.slice(edit.start, edit.end);
	if (old === '' || !/^[^\S\n]+$/u.test(old)) {
		return edit;
	}
	if (edit.text.startsWith(old)) {
		const text = edit.text.slice(old.length);
		return { ...edit, start: edit.end, toStart: edit.toStart + old.length, text };
	}
	return edit.text.endsWith(old)
		? { ...edit, end: edit.start, text: edit.text.slice(0, -old.length) }
		: edit;
}

/** Two words of which one can be the other changed: at least half of the letters are there still. */
function isAlike(a: string, b: string): boolean {
	const length = Math.min(a.length, b.length);
	let [start, end] = [0, 0];
	while (start < length && a[start] === b[start]) start++;
	while (end < length - start && a.at(-1 - end) === b.at(-1 - end)) end++;
	return (start + end) * 2 >= Math.max(a.length, b.length);
}

/** Whether `one` is several of the `words` joined, or was split into them: then all are that word. */
export function isSplitInto(one: string, words: readonly string[]): boolean {
	const parts = words.filter((word) => one.includes(word));
	return parts.length > 1 && parts.join('').length * 2 >= one.length;
}

/**
 * Which of the `words` that are in the place of the one word `old` is that word changed, and not
 * one more: the one that is like it, or the only one that is a number too, or a word too.
 * -1 when it cannot be told.
 */
export function changedWordAt(old: string, words: readonly string[]): number {
	const isNumber = (word: string): boolean => /^\p{N}/u.test(word);
	const alike = words.findIndex((word) => isAlike(old, word));
	const same = words.flatMap((word, at) => (isNumber(word) === isNumber(old) ? at : []));
	return alike < 0 && same.length === 1 ? same[0]! : alike;
}

/**
 * One word that became several, or several of which one is left, as the change of that word and what
 * was put in or taken out beside it. As it is when it cannot be told which word that is.
 */
function perWord(base: string, edit: WordChange): WordChange[] {
	const old = base.slice(edit.start, edit.end);
	const [was, now] = [wordsOf(old), wordsOf(edit.text)];
	if (was.length === now.length || Math.min(was.length, now.length) !== 1) {
		return [edit];
	}
	const isMore = now.length > 1;
	if (isSplitInto(isMore ? was[0]! : now[0]!, isMore ? now : was)) {
		return [edit];
	}
	const at = isMore ? changedWordAt(was[0]!, now) : changedWordAt(now[0]!, was);
	if (at < 0) {
		return [edit];
	}
	const placeOf = (text: string, words: readonly string[], index: number): [number, number] => {
		let end = 0;
		for (const word of words.slice(0, index + 1)) {
			end = text.indexOf(word, end) + word.length;
		}
		return [end - words[index]!.length, end];
	};
	const [start, end] = placeOf(old, was, isMore ? 0 : at);
	const [toStart, toEnd] = placeOf(edit.text, now, isMore ? at : 0);
	// A sign next to the word may be part of it.
	const isApart = (text: string, from: number, to: number): boolean =>
		!/^\S/u.test(text.slice(to)) && !/\S$/u.test(text.slice(0, from));
	if (!isApart(old, start, end) || !isApart(edit.text, toStart, toEnd)) {
		return [edit];
	}
	return [
		[0, start, 0, toStart] as const,
		[start, end, toStart, toEnd] as const,
		[end, old.length, toEnd, edit.text.length] as const,
	].flatMap(([from, until, to, toUntil]) => {
		const text = edit.text.slice(to, toUntil);
		return text === old.slice(from, until)
			? []
			: {
					start: edit.start + from,
					end: edit.start + until,
					text,
					toStart: edit.toStart + to,
				};
	});
}

/** `diffWords`, by words first. */
export const diffWordsFirst = (
	base: string,
	next: string,
	maxEdits?: number,
	same?: (a: number, b: number) => boolean,
): WordChange[] =>
	withNeighbours(
		base,
		diffWords(base, next, maxEdits, same, (from, to) =>
			byWordsFirst({ code: from, text: base }, { code: to, text: next }, maxEdits),
		),
	).flatMap((edit) => perWord(base, edit).map((part) => withoutKeptSpaces(base, part)));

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
