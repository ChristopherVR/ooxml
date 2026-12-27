/**
 * collaboration-paragraphs.ts: which paragraphs of a text are which in another version of it.
 *
 * Compared by letters alone, "two" taken out and "new" put in before "three" share a "t" across
 * the break, and two people's changes then tear a paragraph apart. So whole paragraphs are matched
 * first, and letters are compared only inside a match.
 */
import { diffText } from '../../../text/text-diff';
import type { Alignment } from './collaboration-align';
import { align } from './collaboration-align';
import { linkParagraphs } from './collaboration-paragraph-links';

/** Paragraphs `[from, fromEnd)` became `[to, toEnd)`: one each, or some split up or joined. */
export interface ParagraphMatch {
	from: number;
	fromEnd: number;
	to: number;
	toEnd: number;
}

/** Letters times edits all the comparisons together may look at. */
const MAX_COMPARISONS = 10_000_000;
const MAX_PAIRS = 250_000;
/** Texts longer than this in all are not compared: a collaborator decides how long they are. */
export const MAX_MERGED_LENGTH = 500_000;
/** More than all similar paragraphs together: as many equal ones as possible stay a pair. */
const KEPT = 2 * MAX_MERGED_LENGTH;
const MAX_EDITS = 200;

/** Letters both texts have in the same order. */
function commonLength(a: string, b: string): number {
	if (a === b) {
		return a.length;
	}
	return diffText(a, b, MAX_EDITS).reduce(
		(left, change) => left - (change.fromEnd - change.fromStart),
		a.length,
	);
}

/** An upper limit for `commonLength`, found at once. */
function sharedLetters(a: ReadonlyMap<string, number>, b: ReadonlyMap<string, number>): number {
	let shared = 0;
	for (const [letter, count] of a) {
		shared += Math.min(count, b.get(letter) ?? 0);
	}
	return shared;
}

function lettersOf(text: string): Map<string, number> {
	const letters = new Map<string, number>();
	for (const letter of text) {
		letters.set(letter, (letters.get(letter) ?? 0) + 1);
	}
	return letters;
}

/** Letters of a paragraph that each half of a split one must keep to be known again. */
const MIN_HALF = 3;

/** Whether `whole` is in two paragraphs now, each with more typed around its half. */
function isSplitInto(whole: string, first: string, second: string): boolean {
	let [least, most] = [MIN_HALF, whole.length - MIN_HALF];
	if (least > most || !first.includes(whole.slice(0, least))) {
		return false;
	}
	while (least < most) {
		const middle = Math.ceil((least + most) / 2);
		if (first.includes(whole.slice(0, middle))) {
			least = middle;
		} else {
			most = middle - 1;
		}
	}
	return second.includes(whole.slice(least));
}

/** The matches, in order; paragraphs in none were taken out of `base` or put into `next`. */
export function matchParagraphs(
	base: readonly string[],
	next: readonly string[],
): ParagraphMatch[] {
	if (base.length === 1 && next.length === 1) {
		return [{ from: 0, fromEnd: 1, to: 0, toEnd: 1 }];
	}
	const least = Math.min(base.length, next.length);
	let start = 0;
	while (start < least && base[start] === next[start]) {
		start++;
	}
	let end = 0;
	while (end < least - start && base.at(-1 - end) === next.at(-1 - end)) {
		end++;
	}
	const old = base.slice(start, base.length - end);
	const now = next.slice(start, next.length - end);
	const same = (from: number, to: number): ParagraphMatch => ({
		from,
		fromEnd: from + 1,
		to,
		toEnd: to + 1,
	});
	const matches: ParagraphMatch[] = base.slice(0, start).map((_, index) => same(index, index));
	for (const found of linkParagraphs(old, now, matchChanged(old, now))) {
		matches.push({
			from: found.from + start,
			fromEnd: found.fromEnd + start,
			to: found.to + start,
			toEnd: found.toEnd + start,
		});
	}
	for (let index = end; index > 0; index--) {
		matches.push(same(base.length - index, next.length - index));
	}
	return matches;
}

function matchChanged(base: readonly string[], next: readonly string[]): ParagraphMatch[] {
	if (base.length === 0 || next.length === 0) {
		return [];
	}
	const cheap = base.length * next.length <= MAX_PAIRS;
	const [oldLetters, newLetters] = cheap ? [base.map(lettersOf), next.map(lettersOf)] : [[], []];
	let budget = MAX_COMPARISONS;
	/** Without a number somebody typed in front, which changes with the place in the list. */
	const unnumbered = (text: string): string => text.replace(/^\d{1,9}[.)] /u, '');
	// More than half of the letters in common, and nearly all in a short one, or it is another
	// paragraph: any two short words share some. One that has all letters of the other grew from it.
	const alike = (from: number, to: number): number => {
		const [a, b] = [base[from]!, next[to]!];
		if (a === b) {
			// Any two empty ones are equal.
			return a.trim() === '' ? 1 : KEPT;
		}
		const item = unnumbered(a);
		if (item !== a && item !== '' && item === unnumbered(b)) {
			return a.length;
		}
		const short = Math.min(a.length, b.length);
		const least = Math.min((a.length + b.length) / 4 + 1.25, short - 0.5);
		if (!cheap || short === 0 || budget <= 0) {
			return -1;
		}
		budget -= oldLetters[from]!.size;
		if (sharedLetters(oldLetters[from]!, newLetters[to]!) <= least) {
			return -1;
		}
		budget -= (a.length + b.length) * Math.min(MAX_EDITS, a.length + b.length);
		const common = budget > 0 ? commonLength(a, b) : 0;
		return common > least ? common : -1;
	};
	// Too many to compare each with each: those between the equal ends count as rewritten.
	const found: Alignment = cheap
		? align(base.length, next.length, alike)
		: {
				to: base.map(() => undefined),
				options: () => [],
				gaps: [{ base: [...base.keys()], next: [...next.keys()] }],
			};
	/**
	 * Whether `extra` is letters of `whole` that its match `part` lacks, or has them all behind
	 * something new: a paragraph broken by one person where another was typing.
	 */
	const belongs = (whole: string, part: string, extra: string, first: boolean): boolean => {
		if (whole === part || extra === '' || budget <= 0) {
			return false;
		}
		budget -= 2 * (whole.length + part.length + extra.length) * MAX_EDITS;
		if (first ? isSplitInto(whole, extra, part) : isSplitInto(whole, part, extra)) {
			return true;
		}
		const both = first ? extra + part : part + extra;
		return commonLength(whole, both) - commonLength(whole, part) > extra.length * 0.6;
	};
	const matches: ParagraphMatch[] = [];
	const taken = { base: new Set<number>(), next: new Set<number>() };
	found.to.forEach((to, from) => {
		if (to === undefined) {
			return;
		}
		const match = { from, fromEnd: from + 1, to, toEnd: to + 1 };
		let [old, now] = [base[from]!, next[to]!];
		const free = (gap: 'base' | 'next', index: number): boolean =>
			!taken[gap].has(index) &&
			found.gaps.some(
				(item) => item[gap].includes(index) && item[gap === 'base' ? 'next' : 'base'].length === 0,
			);
		// Whoever broke it once may have done so again.
		const grow = (gap: 'base' | 'next'): boolean => {
			const list = gap === 'next' ? next : base;
			const [start, end] = gap === 'next' ? [match.to, match.toEnd] : [match.from, match.fromEnd];
			const [whole, part] = gap === 'next' ? [old, now] : [now, old];
			for (const [index, isFirst] of [
				[end, false],
				[start - 1, true],
			] as const) {
				if (free(gap, index) && belongs(whole, part, list[index]!, isFirst)) {
					taken[gap].add(index);
					const both = isFirst ? `${list[index]!}\n${part}` : `${part}\n${list[index]!}`;
					if (gap === 'next') {
						now = both;
						match[isFirst ? 'to' : 'toEnd'] += isFirst ? -1 : 1;
					} else {
						old = both;
						match[isFirst ? 'from' : 'fromEnd'] += isFirst ? -1 : 1;
					}
					return true;
				}
			}
			return false;
		};
		if (grow('next')) {
			while (grow('next')) {
				// As long as there is more.
			}
		} else {
			while (grow('base')) {
				// As long as there is more.
			}
		}
		matches.push(match);
	});
	for (const gap of found.gaps) {
		// Typed at the end by one person while another broke it there: "abc", "abc x" and "abc|new x".
		for (const [one, two] of [
			[gap.base, gap.next],
			[gap.next, gap.base],
		] as const) {
			const [from, to] = one === gap.base ? [base, next] : [next, base];
			if (one.length !== 1 || two.length < 2) {
				continue;
			}
			const at = two.find((index, place) => {
				budget -= from[one[0]!]!.length + to[index]!.length;
				return (
					budget > 0 &&
					place + 1 < two.length &&
					isSplitInto(from[one[0]!]!, to[index]!, to[index + 1]!)
				);
			});
			if (at !== undefined) {
				const [single, pair] = [
					[one[0]!, one[0]! + 1],
					[at, at + 2],
				] as const;
				const [old, now] = one === gap.base ? [single, pair] : [pair, single];
				matches.push({ from: old[0], fromEnd: old[1], to: now[0], toEnd: now[1] });
			}
		}
	}
	return matches.sort((a, b) => a.from - b.from);
}
