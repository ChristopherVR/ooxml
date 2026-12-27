/**
 * Three-way merge of an element's text runs (see collaboration-rebase.ts): paragraphs are matched
 * first (collaboration-paragraphs.ts), and the words of a matched one are merged.
 */

import { diffText, type TextChange } from '../../../text/text-diff';
import type { WordChange } from '../../../text/words';
import { diffWordsFirst, wordParts } from '../../../text/words-first';
import type { TextSegment } from '../../index';
import { renumberAutoLists } from './bullet-toggle';
import { matchParagraphs, MAX_MERGED_LENGTH } from './collaboration-paragraphs';
import {
	type Char,
	charsOf,
	isBreak,
	lastEnd,
	lettersOf,
	PARAGRAPH_END,
	paragraphsOf,
	textOf,
	toSegments,
} from './collaboration-rebase-chars';
import {
	type Added,
	type Changes,
	type Part,
	type RebaseTextOptions,
	runTogether,
	settleWords,
	startsOf,
	type Version,
	type VersionEdit,
} from './collaboration-rebase-words';

const lengthOf = (segments: readonly TextSegment[]): number =>
	segments.reduce((total, run) => total + (run.text?.length || 1), 0);

/** Characters times edits the comparison may look at. */
const MAX_COMPARISONS = 20_000_000;

/**
 * The stretches of a change in which the letters that are still there are looked for: the word, or
 * each paragraph. None goes over a paragraph end, or letters of one word would be found in another
 * paragraph, and what is put in at that end would come into the middle of it. With more paragraphs
 * than before, or fewer, only when they are the same letters joined or broken: then each one is
 * where it was, and what the other did to one of them still counts.
 */
function partsOf(was: string, now: string): TextChange[] {
	const words = wordParts(was, now);
	if (words.length > 0) {
		return words;
	}
	const [old, next] = [was.split(PARAGRAPH_END), now.split(PARAGRAPH_END)];
	if (old.length !== next.length) {
		const letters = (text: string): string => text.replace(/\s/gu, '');
		return letters(was) === letters(now)
			? [{ fromStart: 0, fromEnd: was.length, toStart: 0, toEnd: now.length }]
			: [];
	}
	let [from, to] = [0, 0];
	return old.map((text, at) => {
		const part = {
			fromStart: from,
			fromEnd: from + text.length,
			toStart: to,
			toEnd: to + next[at]!.length,
		};
		[from, to] = [part.fromEnd + 1, part.toEnd + 1];
		return part;
	});
}

function changesOf(
	base: readonly Char[],
	next: readonly Char[],
	budget: number,
): Changes & { edits: WordChange[] } {
	const kept: (Char | undefined)[] = [];
	const added = new Map<number, Added>();
	const limit = Math.min(500, Math.floor(budget / (base.length + next.length + 1)));
	const edits = diffWordsFirst(
		textOf(base),
		textOf(next),
		limit,
		(a, b) => next[a]?.format === next[b]?.format,
	);
	let offset = 0;
	const keepUntil = (end: number): void => {
		for (let index = kept.length; index < end; index++) {
			kept.push(next[index + offset]);
		}
	};
	for (const [index, edit] of edits.entries()) {
		const isInsertion = edit.start === edit.end;
		// The letters that a changed word still has keep their place, and what others did to their format.
		const old = textOf(base.slice(edit.start, edit.end));
		const whole = { fromStart: 0, fromEnd: old.length, toStart: 0, toEnd: edit.text.length };
		const parts = isInsertion || edit.text === '' ? [] : partsOf(old, edit.text);
		const inner =
			parts.length === 0
				? [whole]
				: parts.flatMap((part) =>
						diffText(
							old.slice(part.fromStart, part.fromEnd),
							edit.text.slice(part.toStart, part.toEnd),
							limit,
						).map((change) => ({
							fromStart: change.fromStart + part.fromStart,
							fromEnd: change.fromEnd + part.fromStart,
							toStart: change.toStart + part.toStart,
							toEnd: change.toEnd + part.toStart,
						})),
					);
		for (const change of inner) {
			const [start, end] = [edit.start + change.fromStart, edit.start + change.fromEnd];
			keepUntil(start);
			for (let index = start; index < end; index++) {
				kept.push(undefined);
			}
			if (change.toEnd > change.toStart) {
				const order = isInsertion ? 1 : start > edit.start ? 0 : 2;
				const items = next.slice(edit.toStart + change.toStart, edit.toStart + change.toEnd);
				const before = added.get(start);
				const by = items.map(() => index);
				added.set(start, {
					items: [...(before?.items ?? []), ...items],
					by: [...(before?.by ?? []), ...by],
					order: [...(before?.order ?? []), ...items.map(() => order)],
				});
			}
			offset = edit.toStart + change.toEnd - end;
		}
	}
	keepUntil(base.length);
	return { kept, added, edits };
}

/** `next` as a version of `base`, whose paragraphs have these `letters`. */
function versionOf(base: readonly Char[][], next: readonly Char[][], letters: string[]): Version {
	const part = (gone: boolean): Part => ({
		before: [],
		gone,
		typed: false,
		kept: [],
		added: new Map(),
	});
	const parts = [...base.map(() => part(true)), part(false)];
	const allEdits: VersionEdit[] = [];
	const starts = startsOf(base);
	const matches = matchParagraphs(letters, next.map(lettersOf));
	let [place, budget] = [0, MAX_COMPARISONS];
	for (const match of matches) {
		parts[match.from]!.before = next.slice(place, match.to).flat();
		place = match.toEnd;
		const old = base.slice(match.from, match.fromEnd).flat();
		const now = next.slice(match.to, match.toEnd).flat();
		// The ends belong together, whatever is before them.
		const { kept, added, edits } = changesOf(old.slice(0, -1), now.slice(0, -1), budget);
		const first = starts[match.from]!;
		for (const item of added.values()) {
			item.by = item.by.map((index) => index + allEdits.length);
		}
		for (const { start, end, text, toStart } of edits) {
			const items = now.slice(toStart, toStart + text.length);
			allEdits.push({ start: start + first, end: end + first, text, items });
		}
		budget = Math.max(budget - (old.length + now.length), 0);
		kept.push(now.at(-1));
		let start = 0;
		for (let index = match.from; index < match.fromEnd; index++) {
			const { length } = base[index]!;
			const found = parts[index]!;
			found.gone = false;
			found.kept = kept.slice(start, start + length);
			for (const [at, item] of added) {
				if (at >= start && at < start + length) {
					found.added.set(at - start, item);
					found.typed ||= lettersOf(item.items).trim() !== '';
				}
			}
			start += length;
		}
	}
	parts.at(-1)!.before = next.slice(place).flat();
	return { parts, edits: allEdits };
}

/** What one version put in at a place that belongs there in that `order`. */
function pieceOf(added: Added, order: number): Added {
	if (added.isApart) {
		return added.order[0] === order ? added : { ...added, items: [] };
	}
	return { ...added, items: added.items.filter((_item, at) => added.order[at] === order) };
}

const isReadable = ({ char }: Char): boolean => /[\p{L}\p{N}]/u.test(char);

/** The paragraph as it was, for a version that took it out while the other typed in it. */
const asItWas = (part: Part, old: readonly Char[]): Part => ({
	...part,
	gone: false,
	kept: [...old],
});

/**
 * `room` with the typing, deletions and formatting `local` did since `base`. What either person
 * typed stays (the room's first where both typed at one place), also in a paragraph the other took
 * out, which then stays whole; what else either deleted goes, and a character both formatted takes
 * the local format. Nobody is there to ask, so of a word or number that both changed one version
 * stays, whole (`options`), and never a mix of their letters. Every paragraph of the result is one somebody had, or two versions of one
 * paragraph merged. Text too long to merge is the room's.
 */
export function rebaseTextSegments(
	base: readonly TextSegment[],
	local: readonly TextSegment[],
	room: TextSegment[],
	options: RebaseTextOptions = {},
): TextSegment[] {
	if (lengthOf(base) + lengthOf(local) + lengthOf(room) > MAX_MERGED_LENGTH) {
		return room;
	}
	const old = paragraphsOf(charsOf(base));
	const letters = old.map(lettersOf);
	const versions = [local, room].map((next) =>
		versionOf(old, paragraphsOf(charsOf(next)), letters),
	) as [Version, Version];
	const [{ parts: mine }, { parts: theirs }] = versions;
	old.forEach((chars, index) => {
		const [own, other] = [mine[index]!, theirs[index]!];
		if (own.gone && other.typed) {
			mine[index] = asItWas(own, chars);
		} else if (other.gone && own.typed) {
			theirs[index] = asItWas(other, chars);
		}
	});
	settleWords(old, ...versions, options);
	const isGone = (index: number): boolean => mine[index]!.gone || theirs[index]!.gone;
	const result: Char[] = [];
	/** Spaces and paragraph ends since the last character that only the other version took out. */
	let left: { own?: Char | undefined; other?: Char | undefined } = {};
	let isApart = false;
	const add = (item: Char): void => {
		const last = result.at(-1);
		if (left.own && left.other && last && isReadable(last) && isReadable(item)) {
			// Each took out a word with the space on another side of it. A paragraph end that is gone was
			// meant to go.
			result.push(left.own.char === lastEnd.char ? left.other : left.own);
		} else if (isApart && last && /\S/u.test(last.char) && isReadable(item)) {
			result.push({ ...item, char: ' ' });
		}
		[left, isApart] = [{}, false];
		result.push(item);
	};
	const push = (items: readonly Char[] | undefined): void => items?.forEach(add);
	const pushAdded = (added: Added | undefined): void => {
		isApart ||= added?.isApart ?? false;
		push(added?.items);
		isApart ||= added?.isApart ?? false;
	};
	for (let index = 0; index <= old.length; index++) {
		const [own, other] = [mine[index]!, theirs[index]!];
		push(other.before);
		push(own.before);
		const chars = old[index];
		if (!chars || isGone(index)) {
			// What was put back is no part of the paragraph.
			for (const { added } of chars ? [other, own] : []) {
				added.forEach((item) => item.isApart && pushAdded(item));
			}
			continue;
		}
		const last = chars.length - 1;
		for (let at = 0; at <= last; at++) {
			const [theirOwn, myOwn] = [other.added.get(at), own.added.get(at)];
			if (theirOwn && myOwn) {
				// A word put in by one goes before the word that the other changed, not into it.
				let last: { by: Added; items: Char[] } | undefined;
				for (const order of [0, 1, 2]) {
					for (const by of [theirOwn, myOwn]) {
						const piece = pieceOf(by, order);
						const { items } = piece;
						if (items.length === 0) {
							continue;
						}
						if (last && last.by !== by && runTogether(textOf(last.items), textOf(items))) {
							add({ ...items[0]!, char: ' ' });
						}
						pushAdded(piece);
						last = { by, items };
					}
				}
			} else {
				pushAdded(theirOwn);
				pushAdded(myOwn);
			}
			const [a, b] = [own.kept[at], other.kept[at]];
			if (a && b) {
				add(b !== lastEnd && (a === lastEnd || a.format === chars[at]!.format) ? b : a);
			} else if (at === last) {
				// Joined with the next paragraph, unless that went or another came between them.
				const between = mine[index + 1]!.before.length + theirs[index + 1]!.before.length;
				if (isGone(index + 1) || between > 0) {
					add(b ?? a ?? chars[at]!);
				}
			}
			if (!(a && b) && !isReadable(chars[at]!)) {
				left = { own: left.own ?? a, other: left.other ?? b };
			}
		}
	}
	result.pop();
	if (result.length === 0) {
		const run = room.find((item) => !isBreak(item)) ?? { text: '', style: {} };
		return [{ ...run, text: '' }];
	}
	return renumberAutoLists(toSegments(result));
}
