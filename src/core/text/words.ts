/**
 * Text as whole words, for merging two people's changes: a merge by letters makes 155 out of 150
 * and 125, which nobody wrote. The units come from a fixed pattern and not from `Intl.Segmenter`,
 * whose dictionaries differ between browsers and versions: people in one room each merge for
 * themselves and must get the same text.
 */
import { diffText, type TextChange } from './text-diff';

const EAST_ASIAN = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\u30fc';
/** Letters, digits, marks and `_`, but none of the scripts that have no spaces between short words. */
const LETTER = `[^\\P{ID_Continue}${EAST_ASIAN}]`;
const SIGN = '[+\\-\\u2212\\u00b1]';
const GAP = '[ \\u00a0\\u202f\\u2009]';
/** What joins the parts of one word or number: "don't", "10-5", "1,234.5", "a.b/c". */
const JOINT = "['\\u2019.,:/@&\\-\\u2010\\u2011\\u2013\\u2212\\u2044]";
/** "1 234 567", with the spaces of thousands. */
const THOUSANDS = `${GAP}(?=\\p{Nd}{3}(?!\\p{Nd}))`;
const UNIT = new RegExp(
	[
		// A number with its sign, currency, separators and percent.
		`(?:${SIGN}?\\p{Sc}${GAP}?)?${SIGN}?[.,]?(?=\\p{Nd})${LETTER}+(?:(?:${JOINT}|${THOUSANDS})${LETTER}+)*` +
			`(?:${GAP}?[%\\uff05\\u2030\\u2031\\u00b0\\p{Sc}](?!\\p{Nd}))?`,
		// A word. Scripts such as Thai have no spaces either: all up to the next one is a word.
		`${LETTER}+(?:${JOINT}${LETTER}+)*`,
		// A number in Han numerals, a loan word in Katakana, a flag, a line end, white space.
		'[〇零一二三四五六七八九十百千万億亿兆两兩]+',
		'[\\p{Script=Katakana}\\u30fc]+',
		'\\p{Regional_Indicator}{2}',
		'\\r\\n|[\\r\\n\\u2028\\u2029]',
		'[^\\S\\r\\n\\u2028\\u2029]+',
		// Any other character with its marks, so each Han and Hiragana character by itself.
		'[^](?:[\\p{M}\\p{Emoji_Modifier}]|\\u200d[^])*',
	].join('|'),
	'gu',
);
const READABLE = /[\p{L}\p{N}]/u;
const UNSPACED = /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u30fc]+$/u;

/** Whether `text` is all in a script that has no spaces between short words. */
export const isUnspaced = (text: string): boolean => UNSPACED.test(text);

export const wordUnits = (text: string): string[] => text.match(UNIT) ?? [];

/** The units of `text` with something to read in them, without spaces and punctuation. */
export const wordsOf = (text: string): string[] =>
	wordUnits(text).filter((unit) => READABLE.test(unit));

/** `base.slice(start, end)` became `text`. */
export interface WordEdit {
	start: number;
	end: number;
	text: string;
}
export interface WordChange extends TextChange {
	text: string;
}

const MAX_DISTINCT = 60_000;

/**
 * The changes from `base` to `next` in whole words. One of several places for an insertion or a
 * deletion is always the first: " big" after "Hello" and "big " before "world" are the same. `same` tells whether two
 * characters of `next` are also alike in other ways, such as their format.
 */
export function diffWords(
	base: string,
	next: string,
	maxEdits?: number,
	same: (a: number, b: number) => boolean = () => true,
): WordChange[] {
	const lists = [wordUnits(base), wordUnits(next)] as const;
	const ids = new Map<string, number>();
	const coded = lists.map((units) =>
		units
			.map((unit) => {
				const id = ids.get(unit) ?? ids.size;
				ids.set(unit, id);
				// One character for each unit, and none of the halves of a pair.
				return String.fromCharCode(id < 0xd800 ? id : (id + 0x800) & 0xffff);
			})
			.join(''),
	);
	const [from, to] = lists.map((units) => {
		const starts = [0];
		for (const unit of units) starts.push(starts.at(-1)! + unit.length);
		return starts;
	}) as [number[], number[]];
	const [old, units] = lists;
	const alike = (a: number, b: number): boolean => {
		let isSame = units[a] === units[b];
		for (let at = 0; isSame && at < units[a]!.length; at++) {
			isSame = same(to[a]! + at, to[b]! + at);
		}
		return isSame;
	};
	const found =
		ids.size > MAX_DISTINCT
			? base === next
				? []
				: [{ fromStart: 0, fromEnd: old.length, toStart: 0, toEnd: units.length }]
			: diffText(coded[0]!, coded[1]!, maxEdits);
	const changes: WordChange[] = [];
	let floor = 0;
	for (let { fromStart, fromEnd, toStart, toEnd } of found) {
		while (
			fromStart > floor &&
			(fromStart === fromEnd
				? alike(toStart - 1, toEnd - 1)
				: toStart === toEnd && old[fromStart - 1] === old[fromEnd - 1])
		) {
			fromStart--;
			fromEnd--;
			toStart--;
			toEnd--;
		}
		floor = fromEnd;
		const last = changes.at(-1);
		const change = {
			fromStart: from[fromStart]!,
			fromEnd: from[fromEnd]!,
			toStart: to[toStart]!,
			toEnd: to[toEnd]!,
		};
		if (last && last.fromEnd === change.fromStart) {
			last.fromEnd = change.fromEnd;
			last.toEnd = change.toEnd;
			last.text = next.slice(last.toStart, last.toEnd);
		} else changes.push({ ...change, text: next.slice(change.toStart, change.toEnd) });
	}
	return changes;
}

/** Changes of both sides that cannot each be made by itself, and what each makes of that stretch. */
export interface WordClash {
	start: number;
	end: number;
	mine: string;
	theirs: string;
	/** Both only put something in, at the same place, or both only took something out. */
	kind: 'inserted' | 'removed' | 'changed';
	/** Which of the edits of each side it is about: from the first up to the second index. */
	mineEdits: [number, number];
	theirsEdits: [number, number];
}

export const editsOf = (changes: readonly WordChange[]): WordEdit[] =>
	changes.map(({ fromStart, fromEnd, text }) => ({ start: fromStart, end: fromEnd, text }));

/** `base.slice(start, end)` as `edits`, all inside it, leave it. */
export function withEdits(
	base: string,
	edits: readonly WordEdit[],
	start = 0,
	end = base.length,
): string {
	let [text, cursor] = ['', start];
	for (const edit of edits) {
		text += base.slice(cursor, edit.start) + edit.text;
		cursor = edit.end;
	}
	return text + base.slice(cursor, end);
}

const isInsertion = (edit: WordEdit): boolean => edit.start === edit.end;

/**
 * Whether one of two insertions has all of the other at its start or end: that part was written
 * by both.
 */
export function extendsText(long: string, short: string): boolean {
	const [all, part] = [long, short].map((text) => wordUnits(text.trim())) as [string[], string[]];
	return (
		part.length > 0 &&
		(part.every((unit, at) => unit === all[at]) ||
			part.every((unit, at) => unit === all[all.length - part.length + at]))
	);
}

/** The clashes of two versions' changes in whole words, in order (`diffWords`). */
export function wordClashes(
	base: string,
	mine: readonly WordEdit[],
	theirs: readonly WordEdit[],
): WordClash[] {
	if (!mine.length || !theirs.length) return [];
	const known = new Set(
		[base, withEdits(base, mine), withEdits(base, theirs)].flatMap((text) => wordsOf(text)),
	);
	const context = 80;
	/** Whether the changes, made side by side, run two words together. */
	const joins = (first: WordEdit, second: WordEdit): boolean => {
		const [before, after] = [
			wordUnits(base.slice(Math.max(0, first.start - context), first.start)).at(-1) ?? '',
			wordUnits(base.slice(second.end, second.end + context))[0] ?? '',
		];
		const text = first.text + base.slice(first.end, second.start) + second.text;
		return wordsOf(before + text + after).some(
			(word) =>
				!known.has(word) &&
				// The context may have cut a long word.
				!(before.length >= context || after.length >= context),
		);
	};
	const clash = (a: WordEdit, b: WordEdit): boolean => {
		if (a.start < b.end && b.start < a.end) return true;
		const [first, second] =
			a.start < b.start || (a.start === b.start && a.end <= b.end) ? [a, b] : [b, a];
		if (isInsertion(a) && isInsertion(b)) {
			if (a.start !== b.start) return false;
			const [one, other] = [wordsOf(a.text)[0], wordsOf(b.text)[0]];
			return (
				(one !== undefined && one === other) ||
				extendsText(a.text, b.text) ||
				extendsText(b.text, a.text) ||
				a.text === b.text
			);
		}
		const between = base.slice(first.end, second.start);
		// Without spaces it cannot be told where a word ends: what is next to it may belong to it.
		const last = wordUnits(base.slice(first.start, first.end) + first.text).at(-1) ?? '';
		const next = wordUnits(second.text || base.slice(second.start, second.end))[0] ?? '';
		if (
			[...between].length < 2 &&
			isUnspaced(last) &&
			isUnspaced(next) &&
			(between === '' || isUnspaced(between))
		)
			return true;
		if (between !== '') return false;
		// What one put in beside a word is in what the other made of that word.
		const [own, all] = isInsertion(first) ? [first, second] : [second, first];
		const added = new Set(wordsOf(all.text));
		return (
			(isInsertion(own) && wordsOf(own.text).some((word) => added.has(word))) ||
			joins(first, second)
		);
	};
	const clashes: WordClash[] = [];
	let [i, j] = [0, 0];
	while (i < mine.length && j < theirs.length) {
		if (!clash(mine[i]!, theirs[j]!)) {
			const [a, b] = [mine[i]!, theirs[j]!];
			if (a.end < b.end || (a.end === b.end && a.start <= b.start)) i++;
			else j++;
			continue;
		}
		const [first, other] = [i, j];
		for (let grown = true; grown;) {
			grown = false;
			const [ours, others] = [mine.slice(first, i + 1), theirs.slice(other, j + 1)];
			if (i + 1 < mine.length && others.some((edit) => clash(mine[i + 1]!, edit))) {
				i++;
				grown = true;
			} else if (j + 1 < theirs.length && ours.some((edit) => clash(theirs[j + 1]!, edit))) {
				j++;
				grown = true;
			}
		}
		const [ours, others] = [mine.slice(first, ++i), theirs.slice(other, ++j)];
		const start = Math.min(ours[0]!.start, others[0]!.start);
		const end = Math.max(ours.at(-1)!.end, others.at(-1)!.end);
		clashes.push({
			start,
			end,
			mine: withEdits(base, ours, start, end),
			theirs: withEdits(base, others, start, end),
			kind:
				start === end
					? 'inserted'
					: [...ours, ...others].every((edit) => edit.text === '')
						? 'removed'
						: 'changed',
			mineEdits: [first, i],
			theirsEdits: [other, j],
		});
	}
	return clashes;
}
