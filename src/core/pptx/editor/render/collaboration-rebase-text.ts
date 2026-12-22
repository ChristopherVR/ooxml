/**
 * Three-way merge of an element's text runs (see collaboration-rebase.ts): paragraphs are matched
 * first (collaboration-paragraphs.ts), and the characters of a matched one are merged.
 */

import { diffText } from '../../../text/text-diff';
import type { TextSegment } from '../../index';
import { isBulletMarkerSegment, renumberAutoLists } from './bullet-toggle';
import { matchParagraphs } from './collaboration-paragraphs';

/** One character with the run it belongs to; breaks, list markers and empty runs take one too. */
interface Char {
	char: string;
	run: TextSegment;
	format: string;
}

/** Equal for runs formatted alike, whatever the order of their keys and with or without empty ones. */
function formatKey(run: Omit<TextSegment, 'text'>): string {
	return JSON.stringify(run, (key, value: unknown) => {
		if (typeof value !== 'object' || value === null || Array.isArray(value)) {
			return value;
		}
		const entries = Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1));
		return entries.length === 0 && key !== '' ? undefined : Object.fromEntries(entries);
	});
}

const EMPTY_RUN = '\u200B';
/** A list marker is one item, and its number follows from its place (`renumberAutoLists`). */
const MARKER = '\uE000';
/** The end of a paragraph; a line break inside one stays a line feed. */
const PARAGRAPH_END = '\u2029';

const isBreak = (run: TextSegment): boolean =>
	run.isParagraphBreak === true || run.isLineBreak === true;

/** Runs longer than this in all are not merged: a collaborator decides how long they are. */
const MAX_MERGED_LENGTH = 500_000;
/** Characters times edits the comparison may look at. */
const MAX_COMPARISONS = 20_000_000;

function charsOf(segments: readonly TextSegment[]): Char[] {
	const chars: Char[] = [];
	for (const run of segments) {
		const { text: _text, ...rest } = run;
		const marker = isBulletMarkerSegment(run);
		const bulletInfo = { ...run.bulletInfo, paragraphIndex: undefined };
		const format = formatKey(marker ? { ...rest, bulletInfo } : rest);
		const text = run.isParagraphBreak
			? PARAGRAPH_END
			: isBreak(run)
				? '\n'
				: marker
					? MARKER
					: run.text || EMPTY_RUN;
		for (let i = 0; i < text.length; i++) {
			chars.push({ char: text.charAt(i), run, format });
		}
	}
	return chars;
}

const lengthOf = (segments: readonly TextSegment[]): number =>
	segments.reduce((total, run) => total + (run.text?.length || 1), 0);

const textOf = (chars: readonly Char[]): string => chars.map((item) => item.char).join('');

/** What one version did with some characters: what it kept of each, and what it added before it. */
interface Changes {
	kept: (Char | undefined)[];
	added: Map<number, Char[]>;
}

function changesOf(base: readonly Char[], next: readonly Char[], budget: number): Changes {
	const kept: (Char | undefined)[] = [];
	const added = new Map<number, Char[]>();
	let offset = 0;
	const keepUntil = (end: number): void => {
		for (let index = kept.length; index < end; index++) {
			kept.push(next[index + offset]);
		}
	};
	const same = (a: Char | undefined, b: Char | undefined): boolean =>
		a?.char === b?.char && a?.format === b?.format;
	for (const found of diffText(
		textOf(base),
		textOf(next),
		Math.min(500, Math.floor(budget / (base.length + next.length + 1))),
	)) {
		const change = { ...found };
		let shifted = false;
		// " big" after "Hello" and "big " before "world" are one insertion: always the first.
		while (
			change.fromStart === change.fromEnd &&
			change.fromStart > kept.length &&
			same(next[change.toStart - 1], next[change.toEnd - 1])
		) {
			change.fromStart = --change.fromEnd;
			change.toStart--;
			change.toEnd--;
			shifted = true;
		}
		// Two emoji can share the half they end with: never start between the halves of one.
		if (shifted && /^[\uDC00-\uDFFF]$/u.test(next[change.toStart]?.char ?? '')) {
			change.fromStart = ++change.fromEnd;
			change.toStart++;
			change.toEnd++;
		}
		keepUntil(change.fromStart);
		for (let index = change.fromStart; index < change.fromEnd; index++) {
			kept.push(undefined);
		}
		if (change.toEnd > change.toStart) {
			// The one before may be at this very place, now that this one moved to its first.
			const before = added.get(change.fromStart) ?? [];
			added.set(change.fromStart, before.concat(next.slice(change.toStart, change.toEnd)));
		}
		offset = change.toEnd - change.fromEnd;
	}
	keepUntil(base.length);
	return { kept, added };
}

/** The end every last paragraph gets while merging, so that all have one; as the room reads it. */
const lastEnd: Char = {
	char: PARAGRAPH_END,
	run: { text: '', style: {}, isParagraphBreak: true },
	format: '',
};

/** The paragraphs of a text, each with its end. */
function paragraphsOf(chars: readonly Char[]): Char[][] {
	const paragraphs: Char[][] = [[]];
	for (const item of chars) {
		paragraphs.at(-1)!.push(item);
		if (item.char === PARAGRAPH_END) {
			paragraphs.push([]);
		}
	}
	paragraphs.at(-1)!.push(lastEnd);
	return paragraphs;
}

const INVISIBLE = new RegExp(`[${EMPTY_RUN}${MARKER}${PARAGRAPH_END}]`, 'gu');
const lettersOf = (chars: readonly Char[]): string => textOf(chars).replace(INVISIBLE, '');

/** What a version did with one paragraph of the base. */
interface Part extends Changes {
	/** New paragraphs in front of this one. */
	before: Char[];
	gone: boolean;
	/** It is one paragraph with the next now. */
	joined: boolean;
	/** Something to read was put into it. */
	typed: boolean;
}

/** `next` as the paragraphs of `base` and what became of each; the last part only has `before`. */
function partsOf(base: readonly Char[][], next: readonly Char[][], letters: string[]): Part[] {
	const part = (gone: boolean): Part => ({
		before: [],
		gone,
		joined: false,
		typed: false,
		kept: [],
		added: new Map(),
	});
	const parts = [...base.map(() => part(true)), part(false)];
	const matches = matchParagraphs(letters, next.map(lettersOf));
	let [place, budget] = [0, MAX_COMPARISONS];
	for (const match of matches) {
		parts[match.from]!.before = next.slice(place, match.to).flat();
		place = match.toEnd;
		const old = base.slice(match.from, match.fromEnd).flat();
		const now = next.slice(match.to, match.toEnd).flat();
		// The ends belong together, whatever is before them.
		const { kept, added } = changesOf(old.slice(0, -1), now.slice(0, -1), budget);
		budget = Math.max(budget - (old.length + now.length), 0);
		kept.push(now.at(-1));
		let start = 0;
		for (let index = match.from; index < match.fromEnd; index++) {
			const { length } = base[index]!;
			const found = parts[index]!;
			found.gone = false;
			found.kept = kept.slice(start, start + length);
			found.joined = found.kept.at(-1) === undefined;
			for (const [at, items] of added) {
				if (at >= start && at < start + length) {
					found.added.set(at - start, items);
					found.typed ||= lettersOf(items).trim() !== '';
				}
			}
			start += length;
		}
	}
	parts.at(-1)!.before = next.slice(place).flat();
	return parts;
}

/** The paragraph as it was, for a version that took it out while the other typed in it. */
const asItWas = (part: Part, old: readonly Char[]): Part => ({
	...part,
	gone: false,
	kept: [...old],
});

function toSegments(chars: readonly Char[]): TextSegment[] {
	const segments: TextSegment[] = [];
	let last: Char | undefined;
	for (const item of chars) {
		const holder =
			(item.char === EMPTY_RUN && !item.run.text) ||
			(item.char === MARKER && isBulletMarkerSegment(item.run));
		const open = segments.at(-1);
		if (open && last && last.format === item.format && !holder && !isBreak(item.run) && open.text) {
			open.text += item.char;
		} else {
			segments.push({ ...item.run, text: isBreak(item.run) || holder ? item.run.text : item.char });
		}
		last = item;
	}
	return segments;
}

/**
 * `room` with the typing, deletions and formatting `local` did since `base`. What either person
 * typed stays (the room's first where both typed at one place), also in a paragraph the other took
 * out, which then stays whole; what else either deleted goes, and a character both formatted takes
 * the local format. Every paragraph of the result is one somebody had, or two versions of one
 * paragraph merged. Text too long to merge is the room's.
 */
export function rebaseTextSegments(
	base: readonly TextSegment[],
	local: readonly TextSegment[],
	room: TextSegment[],
): TextSegment[] {
	if (lengthOf(base) + lengthOf(local) + lengthOf(room) > MAX_MERGED_LENGTH) {
		return room;
	}
	const old = paragraphsOf(charsOf(base));
	const letters = old.map(lettersOf);
	const mine = partsOf(old, paragraphsOf(charsOf(local)), letters);
	const theirs = partsOf(old, paragraphsOf(charsOf(room)), letters);
	old.forEach((chars, index) => {
		const [own, other] = [mine[index]!, theirs[index]!];
		if (own.gone && other.typed) {
			mine[index] = asItWas(own, chars);
		} else if (other.gone && own.typed) {
			theirs[index] = asItWas(other, chars);
		}
	});
	const isGone = (index: number): boolean => mine[index]!.gone || theirs[index]!.gone;
	const result: Char[] = [];
	const push = (items: readonly Char[] | undefined): void => items?.forEach((i) => result.push(i));
	for (let index = 0; index <= old.length; index++) {
		const [own, other] = [mine[index]!, theirs[index]!];
		push(other.before);
		push(own.before);
		const chars = old[index];
		if (!chars || isGone(index)) {
			continue;
		}
		const last = chars.length - 1;
		for (let at = 0; at <= last; at++) {
			push(other.added.get(at));
			push(own.added.get(at));
			const [a, b] = [own.kept[at], other.kept[at]];
			if (a && b) {
				result.push(b !== lastEnd && (a === lastEnd || a.format === chars[at]!.format) ? b : a);
			} else if (at === last) {
				// Joined with the next paragraph, unless that went or another came between them.
				const between = mine[index + 1]!.before.length + theirs[index + 1]!.before.length;
				if (isGone(index + 1) || between > 0) {
					result.push(b ?? a ?? chars[at]!);
				}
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
