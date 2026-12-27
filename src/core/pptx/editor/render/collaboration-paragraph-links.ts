/**
 * collaboration-paragraph-links.ts: more than one paragraph of a text that belong to one change
 * (collaboration-paragraphs.ts).
 *
 * Somebody who joins two paragraphs and breaks the result elsewhere has words of one old paragraph
 * in two new ones. Taken for a paragraph that went and another that is new, its words would be
 * there twice as soon as somebody else also changed it.
 */
import { wordsOf } from '../../../text/words';
import { diffWordsFirst } from '../../../text/words-first';
import type { ParagraphMatch } from './collaboration-paragraphs';

/** Paragraphs next to each other that are looked at. */
const MAX_CELLS = 60;
/** Characters of all of them together. */
const MAX_LENGTH = 50_000;
const MAX_EDITS = 300;
/** Of the words left over in either: fewer are words that any two paragraphs share. */
const MIN_SHARE = 0.2;
const MIN_LETTERS = 3;

interface Cell extends ParagraphMatch {
	/** The words that are in only one of the two texts. */
	old: string;
	now: string;
}

const lettersIn = (text: string): number =>
	wordsOf(text).reduce((total, word) => total + word.length, 0);

/** The words that `a` and `b` do not have in common, and the letters of those they have. */
function compare(a: string, b: string): { old: string; now: string; common: number } {
	if (a === '' || b === '') {
		return { old: a, now: b, common: 0 };
	}
	let [old, now] = ['', ''];
	for (const { start, end, text } of diffWordsFirst(a, b, MAX_EDITS)) {
		old += `${a.slice(start, end)}\n`;
		now += `${text}\n`;
	}
	return { old, now, common: lettersIn(a) - lettersIn(old) };
}

/** `matches`, with those put together that have words of each other. */
export function linkParagraphs(
	base: readonly string[],
	next: readonly string[],
	matches: readonly ParagraphMatch[],
): readonly ParagraphMatch[] {
	const isWhole = ({ from, fromEnd, to, toEnd }: ParagraphMatch): boolean =>
		fromEnd - from === 1 && toEnd - to === 1 && base[from] === next[to];
	const length = [...base, ...next].reduce((total, text) => total + text.length, 0);
	if (matches.every(isWhole) && matches.length === base.length && matches.length === next.length) {
		return matches;
	}
	if (base.length + next.length > MAX_CELLS || length > MAX_LENGTH) {
		return matches;
	}
	const cellOf = (match: ParagraphMatch): Cell => ({
		...match,
		...compare(
			base.slice(match.from, match.fromEnd).join('\n'),
			next.slice(match.to, match.toEnd).join('\n'),
		),
	});
	const cells: Cell[] = [];
	let [from, to] = [0, 0];
	for (const match of [...matches, undefined]) {
		const [start, toStart] = [match?.from ?? base.length, match?.to ?? next.length];
		for (; from < start; from++) {
			cells.push(cellOf({ from, fromEnd: from + 1, to, toEnd: to }));
		}
		for (; to < toStart; to++) {
			cells.push(cellOf({ from, fromEnd: from, to, toEnd: to + 1 }));
		}
		if (match) {
			cells.push(cellOf(match));
			[from, to] = [match.fromEnd, match.toEnd];
		}
	}
	const isMatch = (cell: Cell): boolean => cell.fromEnd > cell.from && cell.toEnd > cell.to;
	const isLinked = (a: string, b: string): boolean => {
		const least = Math.min(lettersIn(a), lettersIn(b));
		return least >= MIN_LETTERS && compare(a, b).common >= Math.max(MIN_LETTERS, least * MIN_SHARE);
	};
	for (let index = 0; index < cells.length; index++) {
		const first = cells[index]!;
		for (let other = index + 1; other < cells.length; other++) {
			const second = cells[other]!;
			if (isLinked(first.old, second.now) || isLinked(second.old, first.now)) {
				const all = cells.slice(index, other + 1);
				const merged = cellOf({
					from: first.from,
					fromEnd: Math.max(...all.map((cell) => cell.fromEnd)),
					to: Math.min(...all.map((cell) => cell.to)),
					toEnd: Math.max(...all.map((cell) => cell.toEnd)),
				});
				cells.splice(index, all.length, merged);
				// What it has now may belong to the one before, too.
				index = Math.max(index - 2, -1);
				break;
			}
			if (isMatch(second)) {
				break;
			}
		}
	}
	return cells
		.filter(isMatch)
		.map(({ from, fromEnd, to, toEnd }) => ({ from, fromEnd, to, toEnd }));
}
