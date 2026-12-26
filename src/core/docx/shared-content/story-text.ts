// What differs between two versions of one text, as edits of the first.
import type { Piece } from './story-model';

/** `from` to `to` of the old text gives way to `start` to `stop` of the new one. */
export interface TextEdit {
	from: number;
	to: number;
	start: number;
	stop: number;
}

/**
 * One place in a text each: a letter, whole when it has two halves, or an object, which begins with
 * a line break and takes the place of one letter.
 */
export const lettersOf = (pieces: readonly Piece[]): string[] =>
	pieces.flatMap((piece) => ('text' in piece ? [...piece.text] : [`\n${piece.object}`]));
/** Where in the text each of `letters` begins, and where the last ends: a letter can take two. */
function placesOf(letters: readonly string[]): number[] {
	let at = 0;
	return [0, ...letters.map((letter) => (at += letter.startsWith('\n') ? 1 : letter.length))];
}

/** The most work of a search for what is common: letters, each as often as others are changed. */
const MAX_WORK = 2_000_000;

/** `length` letters in both texts, from `from` in the old one and `to` in the new one. */
interface Run {
	from: number;
	to: number;
	length: number;
	last?: Run | undefined;
}

/**
 * What is in both `before` and `after`, first to last, as few letters as can be left out (Myers'
 * greedy search). Nothing where too much differs to look for that.
 */
function common(before: readonly string[], after: readonly string[]): Run[] {
	const all = before.length + after.length;
	/** How far each diagonal `from - to` got, and by which letters. */
	const ends = new Map<number, { from: number; last?: Run | undefined }>();
	const most = before.length && after.length && Math.min(all, MAX_WORK / all);
	for (let changed = 0; changed <= most; changed++)
		for (let line = -changed; line <= changed; line += 2) {
			const [left, above] = [ends.get(line - 1), ends.get(line + 1)];
			const down = above && !(left && left.from >= above.from);
			let { last } = (down ? above : left) ?? {};
			const start = down ? above.from : left ? left.from + 1 : 0;
			let from = start;
			while (from < before.length && before[from] === after[from - line]) from++;
			if (from > start) last = { from: start, to: start - line, length: from - start, last };
			ends.set(line, { from, last });
			if (from < before.length || from - line < after.length) continue;
			const runs: Run[] = [];
			for (; last; last = last.last) runs.push(last);
			return runs.reverse();
		}
	return [];
}

/**
 * The edits that make `after` of `before`, first to last. Letters in both that stand between two
 * edits split them only where there are at least `anchor` of them.
 */
export function textEdits(
	before: readonly string[],
	after: readonly string[],
	anchor: number,
): TextEdit[] {
	let start = 0;
	while (start < before.length && start < after.length && before[start] === after[start]) start++;
	let [end, stop] = [before.length, after.length];
	while (end > start && stop > start && before[end - 1] === after[stop - 1]) {
		end--;
		stop--;
	}
	if (end === start && stop === start) return [];
	const [old, next] = [before.slice(start, end), after.slice(start, stop)];
	const [places, others] = [placesOf(before), placesOf(after)];
	const edits: TextEdit[] = [];
	let [x, y] = [start, start];
	const tail = { from: old.length, to: next.length, length: 0 };
	for (const { from, to, length } of [...common(old, next), tail]) {
		const [left, right] = [start + from, start + to];
		if (left > x || right > y) {
			if (length && length < anchor) continue;
			edits.push({ from: places[x]!, to: places[left]!, start: others[y]!, stop: others[right]! });
		}
		[x, y] = [left + length, right + length];
	}
	return edits;
}
