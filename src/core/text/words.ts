/**
 * Text as whole words, for merging two people's changes: a merge by letters makes 155 out of 150
 * and 125, which nobody wrote. The units come from a fixed pattern and not from `Intl.Segmenter`,
 * whose dictionaries differ between browsers and versions: people in one room each merge for
 * themselves and must get the same text.
 */
import { diffText } from './text-diff';

const { raw } = String;
const EAST_ASIAN = raw`\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u30fc`;
/** Letters, digits, marks and `_`, but none of the scripts that have no spaces between short words. */
const LETTER = raw`[^\P{ID_Continue}${EAST_ASIAN}]`;
const SIGN = raw`[+\-\u2212\u00b1]`;
const GAP = raw`[ \u00a0\u202f\u2009]`;
/** What joins the parts of one word or number: "don't", "10-5", "1,234.5", "a.b/c". */
const JOINT = raw`['\u2019.,:/@&\-\u2010\u2011\u2013\u2212\u2044]`;
/** "1 234 567", with the spaces of thousands. */
const THOUSANDS = raw`${GAP}(?=\p{Nd}{3}(?!\p{Nd}))`;
// In this order (comments inside the pattern would be shipped with it):
// - A number with its sign, currency, separators and percent.
// - A word. Scripts such as Thai have no spaces either: all up to the next one is a word.
// - A number in Han numerals, a loan word in Katakana, a flag, a line end, white space.
// - Any other character with its marks, so each Han and Hiragana character by itself.
const UNIT = new RegExp(
	raw`(?:${SIGN}?\p{Sc}${GAP}?)?${SIGN}?[.,]?(?=\p{Nd})${LETTER}+(?:(?:${JOINT}|${THOUSANDS})${LETTER}+)*(?:${GAP}?[%\uff05\u2030\u2031\u00b0\p{Sc}](?!\p{Nd}))?` +
		raw`|${LETTER}+(?:${JOINT}${LETTER}+)*` +
		'|[〇零一二三四五六七八九十百千万億亿兆两兩]+' +
		raw`|[\p{Script=Katakana}\u30fc]+|\p{Regional_Indicator}{2}|\r\n|[\r\n\u2028\u2029]|[^\S\r\n\u2028\u2029]+` +
		raw`|[^](?:[\p{M}\p{Emoji_Modifier}]|\u200d[^])*`,
	'gu',
);
const READABLE = /[\p{L}\p{N}]/u;
const UNSPACED = new RegExp(`^[${EAST_ASIAN}]+$`, 'u');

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

/** The same, with where `text` starts in the other version. */
export interface WordChange extends WordEdit {
	toStart: number;
}

/** More units than this do not each get a character of their own. */
const MAX_DISTINCT = 60_000;

/**
 * The changes from `base` to `next` in whole words. One of several places for an insertion or a
 * deletion is always the first: " big" after "Hello" and "big " before "world" are the same. `same`
 * tells whether two characters of `next` are also alike in other ways, such as their format, and
 * `compare` finds the changes between texts with one character for each unit.
 */
export function diffWords(
	base: string,
	next: string,
	maxEdits?: number,
	same: (a: number, b: number) => boolean = () => true,
	compare = diffText,
): WordChange[] {
	const ids = new Map<string, number>();
	const read = (text: string) => {
		const starts = [0];
		let code = '';
		for (const unit of wordUnits(text)) {
			const id = ids.get(unit) ?? ids.size;
			ids.set(unit, id);
			// One character for each unit, and none of the halves of a pair.
			code += String.fromCharCode(id < 0xd800 ? id : id + 0x800);
			starts.push(starts.at(-1)! + unit.length);
		}
		return { code, starts };
	};
	const from = read(base);
	const to = read(next);
	if (ids.size > MAX_DISTINCT)
		return base === next ? [] : [{ start: 0, end: base.length, text: next, toStart: 0 }];
	const alike = (a: number, b: number): boolean => {
		const [start, other] = [to.starts[a]!, to.starts[b]!];
		let isSame = to.code[a] === to.code[b];
		for (let at = start; isSame && at < to.starts[a + 1]!; at++)
			isSame = same(at, at - start + other);
		return isSame;
	};
	const changes: WordChange[] = [];
	let floor = 0;
	for (let { fromStart, fromEnd, toStart, toEnd } of compare(from.code, to.code, maxEdits)) {
		while (
			fromStart > floor &&
			(fromStart === fromEnd
				? alike(toStart - 1, toEnd - 1)
				: toStart === toEnd && from.code[fromStart - 1] === from.code[fromEnd - 1])
		) {
			fromStart--;
			fromEnd--;
			toStart--;
			toEnd--;
		}
		floor = fromEnd;
		const start = from.starts[fromStart]!;
		const end = from.starts[fromEnd]!;
		const text = next.slice(to.starts[toStart], to.starts[toEnd]);
		const last = changes.at(-1);
		if (last?.end === start) {
			last.end = end;
			last.text += text;
		} else changes.push({ start, end, text, toStart: to.starts[toStart]! });
	}
	return changes;
}

/** `base.slice(start, end)` as `edits`, all inside it and in order, leave it. */
export function withEdits(
	base: string,
	edits: readonly WordEdit[],
	start = 0,
	end = base.length,
): string {
	let text = '';
	for (const edit of edits) {
		text += base.slice(start, edit.start) + edit.text;
		// Both may have taken out some of the same.
		start = Math.max(start, edit.end);
	}
	return text + base.slice(start, end);
}

export const isInsertion = (edit: WordEdit): boolean => edit.start === edit.end;

/**
 * Whether one of two insertions has all of the other at its start or end: that part was written
 * by both.
 */
export function extendsText(long: string, short: string): boolean {
	const all = wordUnits(long.trim());
	const part = wordUnits(short.trim());
	return (
		part.length > 0 &&
		[0, all.length - part.length].some((from) => part.every((unit, at) => unit === all[from + at]))
	);
}

/** The order of two edits that do not overlap, in the text. */
export const byPlace = (a: WordEdit, b: WordEdit): number => a.start - b.start || a.end - b.end;

/** Changes of both sides that cannot each be made by itself, and what each makes of that stretch. */
export interface WordClash {
	start: number;
	end: number;
	mine: string;
	theirs: string;
	/** Both only put something in, at the same place, or both only took something out. */
	kind: 'inserted' | 'removed' | 'changed';
	/** The edits of both sides it is about, as they were given. */
	edits: WordEdit[];
}

/** How much text beside a change is looked at for the word it touches. */
const CONTEXT = 80;

/** The clashes of two versions' changes in whole words, in order (`diffWords`). */
export function wordClashes(
	base: string,
	mine: readonly WordEdit[],
	theirs: readonly WordEdit[],
): WordClash[] {
	const known = new Set(
		[base, withEdits(base, mine), withEdits(base, theirs)].flatMap((text) => wordsOf(text)),
	);
	const clash = (a: WordEdit, b: WordEdit): boolean => {
		if (a.start < b.end && b.start < a.end) return true;
		if (isInsertion(a) && isInsertion(b)) {
			const word = wordsOf(a.text)[0];
			return (
				a.start === b.start &&
				((word !== undefined && word === wordsOf(b.text)[0]) ||
					extendsText(a.text, b.text) ||
					extendsText(b.text, a.text) ||
					a.text === b.text)
			);
		}
		const [first, second] = [a, b].sort(byPlace) as [WordEdit, WordEdit];
		const between = base.slice(first.end, second.start);
		// Without spaces it cannot be told where a word ends: what is next to it may belong to it.
		const last = wordUnits(base.slice(first.start, first.end) + first.text).at(-1)!;
		const next = wordUnits(second.text || base.slice(second.start, second.end))[0]!;
		if ([...between].length < 2 && [last, next, between || next].every(isUnspaced)) return true;
		if (between) return false;
		// What one put in beside a word is in what the other made of that word.
		const [own, other] = isInsertion(first) ? [first, second] : [second, first];
		const made = new Set(wordsOf(other.text));
		if (isInsertion(own) && wordsOf(own.text).some((word) => made.has(word))) return true;
		// Side by side they run two words together. The context may have cut a long word.
		const before =
			wordUnits(base.slice(Math.max(0, first.start - CONTEXT), first.start)).at(-1) ?? '';
		const after = wordUnits(base.slice(second.end, second.end + CONTEXT))[0] ?? '';
		return (
			before.length < CONTEXT &&
			after.length < CONTEXT &&
			wordsOf(before + first.text + second.text + after).some((word) => !known.has(word))
		);
	};

	const clashes: WordClash[] = [];
	let [i, j] = [0, 0];
	while (i < mine.length && j < theirs.length) {
		const [a, b] = [mine[i]!, theirs[j]!];
		const order = byPlace(a, b);
		// Of two at one place, neither may be passed over before the other's next change is seen.
		const last = order ? 1 : 2;
		if (
			!mine.slice(i, i + last).some((edit) => clash(edit, b)) &&
			!theirs.slice(j, j + last).some((edit) => clash(a, edit))
		) {
			if (order <= 0) i++;
			else j++;
			continue;
		}
		const ours = [mine[i++]!];
		const others = [theirs[j++]!];
		for (;;) {
			const [own, other] = [mine[i], theirs[j]];
			if (own && others.some((edit) => clash(own, edit))) ours.push(mine[i++]!);
			else if (other && ours.some((edit) => clash(other, edit))) others.push(theirs[j++]!);
			else break;
		}
		const edits = [...ours, ...others];
		const start = Math.min(a.start, b.start);
		const end = Math.max(ours.at(-1)!.end, others.at(-1)!.end);
		clashes.push({
			start,
			end,
			mine: withEdits(base, ours, start, end),
			theirs: withEdits(base, others, start, end),
			kind: start === end ? 'inserted' : edits.some((edit) => edit.text) ? 'changed' : 'removed',
			edits,
		});
	}
	return clashes;
}
