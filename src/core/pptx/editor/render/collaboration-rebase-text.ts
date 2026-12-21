/** Character-level three-way merge of an element's text runs (see collaboration-rebase.ts). */

import { diffText } from '../../../text/text-diff';
import type { TextSegment } from '../../index';
import { isBulletMarkerSegment, renumberAutoLists } from './bullet-toggle';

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
		const text = isBreak(run) ? '\n' : marker ? MARKER : run.text || EMPTY_RUN;
		for (let i = 0; i < text.length; i++) {
			chars.push({ char: text.charAt(i), run, format });
		}
	}
	return chars;
}

const lengthOf = (segments: readonly TextSegment[]): number =>
	segments.reduce((total, run) => total + (run.text?.length || 1), 0);

const textOf = (chars: readonly Char[]): string => chars.map((item) => item.char).join('');

/** One version of the text against the base: what it kept of each character, and what it added. */
interface Version {
	kept: (Char | undefined)[];
	added: Map<number, Char[]>;
}

function versionOf(base: readonly Char[], next: readonly Char[]): Version {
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
	const budget = Math.floor(MAX_COMPARISONS / (base.length + next.length + 1));
	for (const found of diffText(textOf(base), textOf(next), Math.min(500, budget))) {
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
 * typed stays (the room's first where both typed at one place), what either deleted goes, and a
 * character both formatted takes the local format. Text too long to merge is the room's.
 */
export function rebaseTextSegments(
	base: readonly TextSegment[],
	local: readonly TextSegment[],
	room: TextSegment[],
): TextSegment[] {
	if (lengthOf(base) + lengthOf(local) + lengthOf(room) > MAX_MERGED_LENGTH) {
		return room;
	}
	const old = charsOf(base);
	const mine = versionOf(old, charsOf(local));
	const theirs = versionOf(old, charsOf(room));
	const result: Char[] = [];
	for (let index = 0; index <= old.length; index++) {
		for (const added of [theirs.added.get(index), mine.added.get(index)]) {
			for (const item of added ?? []) {
				result.push(item);
			}
		}
		const [own, other] = [mine.kept[index], theirs.kept[index]];
		if (own && other) {
			result.push(own.format === old[index]?.format ? other : own);
		}
	}
	return renumberAutoLists(toSegments(result));
}
