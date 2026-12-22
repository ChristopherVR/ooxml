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

/** More units than this do not each get a character of their own. */
const MAX_DISTINCT = 60_000;

/**
 * The changes from `base` to `next`, which differ, in whole words. One of several places for an
 * insertion or a deletion is always the first: " big" after "Hello" and "big " before "world" are
 * the same.
 */
export function wordEdits(base: string, next: string): WordEdit[] {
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
	if (ids.size > MAX_DISTINCT) return [{ start: 0, end: base.length, text: next }];
	const edits: WordEdit[] = [];
	let floor = 0;
	for (const { fromStart, fromEnd, toStart, toEnd } of diffText(from.code, to.code)) {
		let back = 0;
		const isRepeated = ({ code }: typeof from, first: number, last: number): boolean =>
			code[first - back - 1] === code[last - back - 1];
		while (
			fromStart - back > floor &&
			(fromStart === fromEnd
				? isRepeated(to, toStart, toEnd)
				: toStart === toEnd && isRepeated(from, fromStart, fromEnd))
		)
			back++;
		floor = fromEnd - back;
		const start = from.starts[fromStart - back]!;
		const end = from.starts[floor]!;
		const text = next.slice(to.starts[toStart - back], to.starts[toEnd - back]);
		const previous = edits.at(-1);
		if (previous?.end === start) {
			previous.end = end;
			previous.text += text;
		} else edits.push({ start, end, text });
	}
	return edits;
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
