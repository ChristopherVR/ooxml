/**
 * Notes edited as plain text, where an equation is the characters `[Equation]`. To the reader that is
 * one thing: what is typed next to it or even into it leaves it whole, and taking a character from
 * it takes all of it, so no remains of the placeholder are ever saved as text. The same characters
 * typed by the reader are text.
 */
import type { TextSegment } from '../../core/types';
import { commonPrefixLength, commonSuffixLength } from './collaboration-text-merge';
import { editSegmentsText, segmentsPlainText } from './segments-text-edit';

/** Where an equation starts and ends in the text. */
type Place = readonly [start: number, end: number];

interface Edit {
	/** Where the replaced characters of the old text start and end. */
	start: number;
	end: number;
	inserted: string;
}

/** The one edit that turns `old` into `now`; `caret` settles which of two equal pieces it was. */
function findEdit(old: string, now: string, caret: number | undefined): Edit {
	let start = commonPrefixLength(old, now);
	const tail = commonSuffixLength(old, now, start);
	let end = old.length - tail;
	let last = now.length - tail;
	// Something typed before its like, or the first of two that was deleted, looks like the second.
	const shift = caret === undefined ? 0 : last - caret;
	if (shift > 0 && shift <= start && (start === end || start === last)) {
		const longer = start === end ? now : old;
		const until = start === end ? last : end;
		if (longer.slice(start - shift, start) === longer.slice(until - shift, until)) {
			start -= shift;
			end -= shift;
			last -= shift;
		}
	}
	return { start, end, inserted: now.slice(start, last) };
}

/** `edit` with the pieces at `places` (start and end in the old text) left whole or taken whole. */
function withWholePieces(edit: Edit, places: readonly Place[], old: string, now: string): Edit {
	let { start, end, inserted } = edit;
	const within = (at: number) => places.find(([from, to]) => from < at && at < to);
	const cut = within(start);
	if (cut) {
		const [from, to] = cut;
		// Typed before the piece, something that starts as the piece does.
		if (commonSuffixLength(old, now, from) >= old.length - from)
			return { start: from, end: from, inserted: now.slice(from, now.length - old.length + from) };
		if (start === end) return { start: to, end: to, inserted };
		start = from;
	}
	const torn = within(end);
	if (torn) end = torn[1];
	return { start, end, inserted };
}

/**
 * `edit` as several that each leave the equations in it: a longer text was put in the place of one
 * that held equations, and it names as many.
 */
function aroundNamed(edit: Edit, places: readonly Place[], old: string): Edit[] {
	const replaced = places.filter(([from, to]) => from >= edit.start && to <= edit.end);
	const [first] = replaced;
	if (!first) return [edit];
	const pieces = edit.inserted.split(old.slice(...first));
	if (pieces.length !== replaced.length + 1) return [edit];
	return pieces.map((inserted, index) => ({
		start: replaced[index - 1]?.[1] ?? edit.start,
		end: replaced[index]?.[0] ?? edit.end,
		inserted,
	}));
}

const placesOf = (segments: readonly TextSegment[]): Place[] => {
	const places: Place[] = [];
	let length = 0;
	for (const { equationXml, text } of segments) {
		if (equationXml) places.push([length, length + text.length]);
		length += text.length;
	}
	return places;
};

/** A character for each equation that no other has, while the texts are compared. */
const stand = (index: number): string => String.fromCodePoint(0xf0000 + (index % 0xfffd));

function apply(segments: readonly TextSegment[], { start, end, inserted }: Edit): TextSegment[] {
	const places = placesOf(segments);
	const standing = segments.map((segment, index) =>
		segment.equationXml ? { ...segment, text: stand(index) } : segment,
	);
	const text = segmentsPlainText(standing);
	/** A place in the text, in the one that has a single character for each equation. */
	const placed = (at: number): number =>
		places.reduce((sum, [from, to]) => (to <= at ? sum - (to - from) + stand(0).length : sum), at);
	const before = `${text.slice(0, placed(start))}${inserted}`;
	const caret = Array.from(before).length;
	const texts = new Map(segments.map(({ equationXml, text: own }) => [equationXml, own]));
	return editSegmentsText(standing, `${before}${text.slice(placed(end))}`, caret).map((segment) =>
		segment.equationXml ? { ...segment, text: texts.get(segment.equationXml)! } : segment,
	);
}

/** Where the edit of `text` ended, in the text of the runs that `editTextAroundEquations` returns. */
export function plainEditEnd(
	segments: readonly TextSegment[],
	text: string,
	caret?: number,
): number {
	const old = segmentsPlainText(segments);
	const edit = withWholePieces(findEdit(old, text, caret), placesOf(segments), old, text);
	return edit.start + edit.inserted.length;
}

/**
 * The runs after their text was edited as plain text: text that was not edited keeps its format.
 * `caret` is where the edit ended in `text`, when that is known.
 */
export function editTextAroundEquations(
	segments: readonly TextSegment[],
	text: string,
	caret?: number,
): TextSegment[] {
	const places = placesOf(segments);
	if (places.length === 0) return editSegmentsText(segments, text);
	const old = segmentsPlainText(segments);
	const edit = withWholePieces(findEdit(old, text, caret), places, old, text);
	// From the last, so the places of those before it stay what they are.
	return aroundNamed(edit, places, old).reduceRight<readonly TextSegment[]>(
		apply,
		segments,
	) as TextSegment[];
}
