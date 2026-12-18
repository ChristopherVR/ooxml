/** Character-level three-way merge of an element's text runs (see collaboration-rebase.ts). */

import { diffText } from '../../../text/text-diff';
import type { TextSegment } from '../../index';

/** One character with the run it belongs to; breaks and empty runs take one character too. */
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

const isBreak = (run: TextSegment): boolean =>
	run.isParagraphBreak === true || run.isLineBreak === true;

function charsOf(segments: readonly TextSegment[]): Char[] {
	return segments.flatMap((run) => {
		const { text: _text, ...rest } = run;
		const format = formatKey(rest);
		const text = isBreak(run) ? '\n' : run.text || EMPTY_RUN;
		return Array.from({ length: text.length }, (_, i) => ({ char: text.charAt(i), run, format }));
	});
}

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
	for (const found of diffText(textOf(base), textOf(next))) {
		const change = { ...found };
		// " big" after "Hello" and "big " before "world" are one insertion: always the first.
		while (
			change.fromStart === change.fromEnd &&
			change.fromStart > kept.length &&
			same(next[change.toStart - 1], next[change.toEnd - 1])
		) {
			change.fromStart = --change.fromEnd;
			change.toStart--;
			change.toEnd--;
		}
		keepUntil(change.fromStart);
		for (let index = change.fromStart; index < change.fromEnd; index++) {
			kept.push(undefined);
		}
		if (change.toEnd > change.toStart) {
			added.set(change.fromStart, next.slice(change.toStart, change.toEnd));
		}
		offset = change.toEnd - change.fromEnd;
	}
	keepUntil(base.length);
	return { kept, added };
}

/**
 * What both versions added at one place. Text being typed reaches the room before the editor's
 * own slides have it, so typing that the other version already contains is the same typing.
 */
function bothAdded(local: readonly Char[] = [], room: readonly Char[] = []): readonly Char[] {
	const [mine, theirs] = [textOf(local), textOf(room)];
	return theirs.includes(mine) ? room : mine.includes(theirs) ? local : [...room, ...local];
}

function toSegments(chars: readonly Char[]): TextSegment[] {
	const segments: TextSegment[] = [];
	let last: Char | undefined;
	for (const item of chars) {
		const holder = item.char === EMPTY_RUN && !item.run.text;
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
 * typed stays, what either deleted goes, and a character both formatted takes the local format.
 */
export function rebaseTextSegments(
	base: readonly TextSegment[],
	local: readonly TextSegment[],
	room: readonly TextSegment[],
): TextSegment[] {
	const old = charsOf(base);
	const mine = versionOf(old, charsOf(local));
	const theirs = versionOf(old, charsOf(room));
	const result: Char[] = [];
	for (let index = 0; index <= old.length; index++) {
		result.push(...bothAdded(mine.added.get(index), theirs.added.get(index)));
		const [own, other] = [mine.kept[index], theirs.kept[index]];
		if (own && other) {
			result.push(own.format === old[index]?.format ? other : own);
		}
	}
	return toSegments(result);
}
