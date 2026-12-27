/**
 * collaboration-text-merge.ts: character-level in-place merging of a desired
 * text state into a live Y.Text.
 *
 * `reconcileTextBody` used to replace the whole Y.Text whenever the canonical
 * decoded form differed, which made concurrent edits to the SAME text element
 * collide at element granularity (last writer wins). This module instead
 * applies a minimal edit script to the existing Y.Text:
 *
 *  - edits to separate words of a paragraph keep the intervening Y.Text items,
 *    including the identities a peer may have edited. A change that
 *    crosses a paragraph break is found paragraph by paragraph instead
 *    (collaboration-paragraphs.ts), so that it takes out or puts in whole
 *    paragraphs and two peers' changes cannot tear one apart
 *  - attribute reconcile: walk the current and desired attribute runs by
 *    position and `format()` only the ranges whose attributes differ
 *
 * Because each peer submits a minimal delta, Yjs merges concurrent edits to
 * the same run at character granularity (e.g. one peer prepends while another
 * appends, both survive).
 */

import type { DeltaOp, YTextLike } from './collaboration-text-codec';
import { isYTextLike } from './collaboration-text-codec';
import { matchParagraphs, MAX_MERGED_LENGTH } from './collaboration-paragraphs';
import { at } from '../../../geometry/indexed';
import { wordsOf } from '../../../text/words';
import { diffWordsFirst, wordParts } from '../../../text/words-first';

/** Y.Text surface needed for in-place edits (delete/format on top of insert). */
export interface YTextEditableLike extends YTextLike {
	delete: (index: number, length: number) => void;
	format: (index: number, length: number, attributes: Record<string, string | null>) => void;
}

export function isYTextEditable(value: unknown): value is YTextEditableLike {
	return (
		isYTextLike(value) &&
		typeof (value as YTextEditableLike).delete === 'function' &&
		typeof (value as YTextEditableLike).format === 'function'
	);
}

const isHighSurrogate = (code: number): boolean => code >= 0xd800 && code <= 0xdbff;
const isLowSurrogate = (code: number): boolean => code >= 0xdc00 && code <= 0xdfff;

function opsText(ops: DeltaOp[]): string {
	let text = '';
	for (const op of ops) {
		if (typeof op.insert === 'string') {
			text += op.insert;
		}
	}
	return text;
}

export function commonPrefixLength(a: string, b: string): number {
	const max = Math.min(a.length, b.length);
	let i = 0;
	while (i < max && a.charCodeAt(i) === b.charCodeAt(i)) {
		i++;
	}
	// Never cut between a surrogate pair.
	if (i > 0 && isHighSurrogate(a.charCodeAt(i - 1))) {
		i--;
	}
	return i;
}

export function commonSuffixLength(a: string, b: string, prefix: number): number {
	const max = Math.min(a.length, b.length) - prefix;
	let i = 0;
	while (i < max && a.charCodeAt(a.length - i - 1) === b.charCodeAt(b.length - i - 1)) {
		i++;
	}
	if (i > 0 && isLowSurrogate(a.charCodeAt(a.length - i))) {
		i--;
	}
	return i;
}

/** The text with every paragraph break as a character of its own, unlike a line break. */
function opsParagraphs(ops: DeltaOp[]): string[] {
	let text = '';
	for (const op of ops) {
		if (typeof op.insert === 'string') {
			text += op.attributes?.pb ? op.insert.replaceAll('\n', '\u2029') : op.insert;
		}
	}
	return text.split('\u2029');
}

/** `from.slice(at, end)` became `to.slice(toAt, toEnd)`. */
interface Span {
	at: number;
	end: number;
	toAt: number;
	toEnd: number;
}

/** What differs between two texts, or between the parts of them that start at the offsets. */
function changedSpan(from: string, to: string, offset = 0, toOffset = 0): Span {
	const prefix = commonPrefixLength(from, to);
	const suffix = commonSuffixLength(from, to, prefix);
	return {
		at: offset + prefix,
		end: offset + from.length - suffix,
		toAt: toOffset + prefix,
		toEnd: toOffset + to.length - suffix,
	};
}

/** The changes from one text to the other, whole paragraphs or inside one, in order. */
function changedSpans(from: string[], to: string[]): Span[] {
	const before = from.join('\n');
	const after = to.join('\n');
	const whole = changedSpan(before, after);
	const startsOf = (paragraphs: readonly string[]): number[] => {
		const starts = [0];
		for (const text of paragraphs) {
			starts.push(starts.at(-1)! + text.length + 1);
		}
		return starts;
	};
	const [starts, toStarts] = [startsOf(from), startsOf(to)];
	const inside = (offsets: readonly number[], start: number, end: number): boolean =>
		!offsets.some((offset) => offset > start && offset <= end);
	if (starts.at(-1)! + toStarts.at(-1)! > MAX_MERGED_LENGTH) {
		return [whole];
	}
	const spans: Span[] = [];
	// Bound the extra Y.Text operations across the entire shape, not per paragraph.
	let remaining = 200;
	/**
	 * `span` is all that differs between two stretches of paragraphs. They are compared by words, a
	 * paragraph end being one: whoever breaks a paragraph writes the break and leaves the words alone,
	 * or two people who both do so write the words after it twice.
	 */
	const addChanges = (
		span: Span,
		[index, end]: readonly [number, number],
		[toIndex, toEnd]: readonly [number, number],
	): void => {
		if ((span.end === span.at && span.toEnd === span.toAt) || remaining < 1) {
			spans.push(span);
			return;
		}
		const [start, toStart] = [starts[index]!, toStarts[toIndex]!];
		const old = from.slice(index, end).join('\n');
		const next = to.slice(toIndex, toEnd).join('\n');
		// Whole words: a letter that two different words share is not text that stayed, and a peer
		// deleting the old word would take it out of the new one. Nor is the space between two words
		// that were both replaced.
		const changes: Span[] = [];
		for (const edit of diffWordsFirst(old, next, remaining)) {
			const last = changes.at(-1);
			const toEnd = edit.toStart + edit.text.length;
			const between = last && old.slice(last.end, edit.start);
			const isInside =
				last &&
				last.end > last.at &&
				last.toEnd > last.toAt &&
				edit.end > edit.start &&
				edit.text !== '';
			if (last && isInside && !between!.includes('\n') && wordsOf(between!).length === 0) {
				[last.end, last.toEnd] = [edit.end, toEnd];
			} else {
				changes.push({ at: edit.start, end: edit.end, toAt: edit.toStart, toEnd });
			}
		}
		remaining -= changes.length;
		for (const { at, end, toAt, toEnd } of changes) {
			const [was, now] = [old.slice(at, end), next.slice(toAt, toEnd)];
			const [from, to] = [start + at, toStart + toAt];
			const parts = wordParts(was, now);
			if (was.includes('\n') && was.replaceAll('\n', '') === now) {
				// Only joined: whoever takes one of the paragraphs out, or puts one between them, still can.
				for (
					let place = was.indexOf('\n'), gone = 0;
					place >= 0;
					place = was.indexOf('\n', place + 1)
				) {
					const toAt = to + place - gone++;
					spans.push({ at: from + place, end: from + place + 1, toAt, toEnd: toAt });
				}
				continue;
			}
			if (parts.length === 0) {
				spans.push({ at: from, end: start + end, toAt: to, toEnd: toStart + toEnd });
			}
			// The letters of the word that are still there stay, and what is around it is not part of it.
			for (const { fromStart: i, fromEnd: j, toStart: k, toEnd: l } of parts) {
				const part = changedSpan(was.slice(i, j), now.slice(k, l), from + i, to + k);
				if (part.end > part.at || part.toEnd > part.toAt) {
					spans.push(part);
				}
			}
		}
	};
	if (inside(starts, whole.at, whole.end) && inside(toStarts, whole.toAt, whole.toEnd)) {
		const holding = (offsets: readonly number[], place: number): number =>
			offsets.filter((offset) => offset <= place).length - 1;
		const [index, toIndex] = [holding(starts, whole.at), holding(toStarts, whole.toAt)];
		// A line feed in a run looks like a paragraph end, but is none.
		const isSamePart =
			whole.at - (starts[index] ?? 0) === whole.toAt - (toStarts[toIndex] ?? 0) &&
			(starts[index + 1] ?? 0) - whole.end === (toStarts[toIndex + 1] ?? 0) - whole.toEnd;
		if (isSamePart) {
			addChanges(whole, [index, index + 1], [toIndex, toIndex + 1]);
			return spans;
		}
	}
	let [place, toPlace] = [0, 0];
	for (const match of matchParagraphs(from, to)) {
		// Each paragraph goes, or comes, with the break after it.
		spans.push({
			at: starts[place]!,
			end: starts[match.from]!,
			toAt: toStarts[toPlace]!,
			toEnd: toStarts[match.to]!,
		});
		const span = changedSpan(
			from.slice(match.from, match.fromEnd).join('\n'),
			to.slice(match.to, match.toEnd).join('\n'),
			starts[match.from],
			toStarts[match.to],
		);
		addChanges(span, [match.from, match.fromEnd], [match.to, match.toEnd]);
		[place, toPlace] = [match.fromEnd, match.toEnd];
	}
	// The last ones have no break after them, so they take the one before.
	const last = (offsets: number[], index: number): [number, number] => [
		Math.max(offsets[index]! - (place > 0 ? 1 : 0), 0),
		offsets.at(-1)! - 1,
	];
	const [at, end] = last(starts, place);
	const [toAt, toEnd] = last(toStarts, toPlace);
	spans.push({ at, end, toAt, toEnd });
	return spans.filter((span) => span.end > span.at || span.toEnd > span.toAt);
}

/**
 * Insert the desired-text span [from, to) into `ytext` at `at`, carrying each desired
 * op's attributes so no character inherits formatting from its neighbour.
 */
function insertSpanWithAttrs(
	ytext: YTextEditableLike,
	desiredOps: DeltaOp[],
	from: number,
	to: number,
	at = from,
): void {
	let opStart = 0;
	let index = at;
	for (const op of desiredOps) {
		if (typeof op.insert !== 'string') {
			continue;
		}
		const opEnd = opStart + op.insert.length;
		const start = Math.max(opStart, from);
		const end = Math.min(opEnd, to);
		if (start < end) {
			const chunk = op.insert.slice(start - opStart, end - opStart);
			// Explicit attrs always: attribute-less inserts inherit the previous
			// character's formatting in Yjs (the style-bleed bug).
			ytext.insert(index, chunk, (op.attributes ?? {}) as Record<string, string>);
			index += chunk.length;
		}
		opStart = opEnd;
	}
}

function attrsEqual(a: Record<string, unknown>, b: Record<string, unknown>): boolean {
	const aKeys = Object.keys(a);
	if (aKeys.length !== Object.keys(b).length) {
		return false;
	}
	return aKeys.every((k) => a[k] === b[k]);
}

/**
 * Bring the attribute runs of `ytext` (whose plain text already matches the
 * desired ops) in line with the desired attributes, formatting only the
 * ranges that differ.
 */
function reconcileAttributeRuns(ytext: YTextEditableLike, desiredOps: DeltaOp[]): void {
	const currentOps = ytext.toDelta().filter((op) => typeof op.insert === 'string');
	let ci = 0;
	let cOff = 0;
	let pos = 0;
	for (const dop of desiredOps) {
		if (typeof dop.insert !== 'string') {
			continue;
		}
		const dAttrs = (dop.attributes ?? {}) as Record<string, string>;
		let remaining = dop.insert.length;
		while (remaining > 0 && ci < currentOps.length) {
			const cText = at(currentOps, ci).insert as string;
			const len = Math.min(cText.length - cOff, remaining);
			const cAttrs = (at(currentOps, ci).attributes ?? {}) as Record<string, string>;
			if (!attrsEqual(cAttrs, dAttrs)) {
				const patch: Record<string, string | null> = {};
				for (const key of Object.keys(dAttrs)) {
					if (cAttrs[key] !== dAttrs[key]) {
						patch[key] = dAttrs[key];
					}
				}
				for (const key of Object.keys(cAttrs)) {
					if (!(key in dAttrs)) {
						patch[key] = null;
					}
				}
				ytext.format(pos, len, patch);
			}
			pos += len;
			remaining -= len;
			cOff += len;
			if (cOff >= cText.length) {
				ci++;
				cOff = 0;
			}
		}
	}
}

/**
 * Apply the minimal edit script that turns the live `ytext` into the state
 * described by `desiredOps`. Returns false (leaving the caller to fall back
 * to wholesale replacement) if the text diff did not converge.
 *
 * Must be called inside a Y.Doc transaction when the text is integrated.
 */
export function mergeDeltaIntoYText(ytext: YTextEditableLike, desiredOps: DeltaOp[]): boolean {
	const currentOps = ytext.toDelta();
	const desiredText = opsText(desiredOps);

	if (opsText(currentOps) !== desiredText) {
		for (const { at: from, end, toAt, toEnd } of changedSpans(
			opsParagraphs(currentOps),
			opsParagraphs(desiredOps),
		)) {
			// Everything before it is as desired already. What replaces something goes in before that is
			// taken out, and inside the word: next to it is where somebody else may be writing.
			const isWordStart = toAt === 0 || !/[\p{L}\p{N}]/u.test(desiredText.charAt(toAt - 1));
			const first = Math.min(end - from, isWordStart && toEnd > toAt ? 1 : 0);
			insertSpanWithAttrs(ytext, desiredOps, toAt, toEnd, toAt + first);
			if (end - from > first) {
				ytext.delete(toEnd + first, end - from - first);
			}
			if (first > 0) {
				ytext.delete(toAt, first);
			}
		}
		if (opsText(ytext.toDelta()) !== desiredText) {
			return false;
		}
	}

	reconcileAttributeRuns(ytext, desiredOps);
	return true;
}
