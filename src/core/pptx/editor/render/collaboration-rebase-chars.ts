/** A text's runs as characters, which `rebaseTextSegments` (collaboration-rebase-text.ts) merges. */

import { copyTextMediaSources, textMediaSource } from '../../core/utils/text-media-provenance';
import type { TextSegment } from '../../index';
import { isBulletMarkerSegment } from './bullet-toggle';

/** One character with the run it belongs to; breaks, list markers and empty runs take one too. */
export interface Char {
	char: string;
	run: TextSegment;
	format: string;
}

/** Equal for runs formatted alike, whatever the order of their keys and with or without empty ones. */
function formatKey(run: Omit<TextSegment, 'text'>): string {
	return JSON.stringify(run, function (this: object, key, value: unknown) {
		// Visually identical fills can come from different room media. Do not coalesce
		// the runs and discard one of those sources as part of a text merge.
		if (typeof value === 'string') return textMediaSource(this, key, value) ?? value;
		if (typeof value !== 'object' || value === null || Array.isArray(value)) {
			return value;
		}
		const entries = Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1));
		if (entries.length === 0 && key !== '') return undefined;
		const sorted = Object.fromEntries(entries);
		copyTextMediaSources(value, sorted);
		return sorted;
	});
}

export const EMPTY_RUN = '\u200B';
/** A list marker is one item, and its number follows from its place (`renumberAutoLists`). */
const MARKER = '\uE000';
/** The end of a paragraph; a line break inside one stays a line feed. */
export const PARAGRAPH_END = '\u2029';

export const isBreak = (run: TextSegment): boolean =>
	run.isParagraphBreak === true || run.isLineBreak === true;

export function charsOf(segments: readonly TextSegment[]): Char[] {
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

export const textOf = (chars: readonly Char[]): string => chars.map((item) => item.char).join('');

/** The end every last paragraph gets while merging, so that all have one; as the room reads it. */
export const lastEnd: Char = {
	char: PARAGRAPH_END,
	run: { text: '', style: {}, isParagraphBreak: true },
	format: '',
};

/** The paragraphs of a text, each with its end. */
export function paragraphsOf(chars: readonly Char[]): Char[][] {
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

export const INVISIBLE = new RegExp(`[${EMPTY_RUN}${MARKER}${PARAGRAPH_END}]`, 'gu');
export const lettersOf = (chars: readonly Char[]): string => textOf(chars).replace(INVISIBLE, '');

export function toSegments(chars: readonly Char[]): TextSegment[] {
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
