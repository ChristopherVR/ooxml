import { isEastAsianChar } from './east-asian';
import { prohibitedAtLineEnd, prohibitedAtLineStart, type KinsokuSets } from './kinsoku';

export interface WrapStyledRunsOptions<T = unknown> {
	/** Break an oversized word at grapheme boundaries. Otherwise it overflows intact. */
	breakWords?: boolean;
	/** Available width of the first line when its start differs from the remaining lines. */
	firstLineWidth?: number;
	/** Allow a line to end after a hyphen that follows a letter. */
	breakAfterHyphen?: boolean;
	/**
	 * Allow a line to end next to an East Asian character of this run, which has no spaces around
	 * it, unless its line-start and line-end sets forbid it. `undefined` keeps the run's words whole.
	 */
	eastAsianBreaks?: (run: T) => KinsokuSets | undefined;
}

interface Piece<T> {
	run: T;
	source: number;
	text: string;
}
interface Group<T> {
	kind: 'word' | 'space' | 'break';
	pieces: Piece<T>[];
}
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

const firstOf = (text: string) => (text ? String.fromCodePoint(text.codePointAt(0) ?? 0) : '');
const lastCharacter = (text: string) => Array.from(text.slice(-2)).at(-1) ?? '';

/** Whether a line may end between two adjacent characters, one of them East Asian. */
function breaksBetween(before: string, after: string, sets: KinsokuSets): boolean {
	return (
		!!before &&
		!!after &&
		(isEastAsianChar(before) || isEastAsianChar(after)) &&
		!prohibitedAtLineEnd(before, sets) &&
		!prohibitedAtLineStart(after, sets)
	);
}

/** The pieces of an unspaced token that a line may end between. */
function splitEastAsian(token: string, sets: KinsokuSets): string[] {
	if (!Array.from(token).some(isEastAsianChar)) return [token];
	const parts: string[] = [];
	let part = '';
	for (const { segment } of graphemes.segment(token)) {
		if (part && breaksBetween(lastCharacter(part), segment, sets)) {
			parts.push(part);
			part = '';
		}
		part += segment;
	}
	return [...parts, part];
}

/**
 * Format-neutral horizontal flow, retaining run properties and explicit empty lines.
 * A word can span formatting runs; automatic line edges discard separating spaces.
 * Nonbreaking spaces remain inside words. The host owns font measurement and units.
 */
export function wrapStyledRuns<T extends { text: string }>(
	runs: readonly T[],
	maxWidth: number,
	measure: (content: string, run: T) => number,
	options: WrapStyledRunsOptions<T> = {},
): T[][] {
	const groups: Group<T>[] = [];
	// Unwrapped text needs no widths, whose cost grows with the square of the line.
	const wraps = maxWidth !== Infinity || (options.firstLineWidth ?? maxWidth) !== Infinity;
	const { eastAsianBreaks } = options;
	const separators = options.breakAfterHyphen
		? /(\r\n|[\r\n]|[ \t]+)|(?<=-)/u
		: /(\r\n|[\r\n]|[ \t]+)/u;
	for (const [source, run] of runs.entries()) {
		for (const token of run.text.split(separators).filter(Boolean)) {
			const sets = wraps ? eastAsianBreaks?.(run) : undefined;
			const kind = /^[\r\n]+$/u.test(token) ? 'break' : /^[ \t]+$/u.test(token) ? 'space' : 'word';
			let group = groups.at(-1);
			const previous = group?.pieces.at(-1)?.text ?? '';
			const afterHyphen =
				options.breakAfterHyphen &&
				(/\p{L}-$/u.test(previous) ||
					(previous === '-' && /\p{L}$/u.test(group?.pieces.at(-2)?.text ?? '')));
			if (
				!group ||
				group.kind !== kind ||
				kind === 'break' ||
				afterHyphen ||
				(sets && kind === 'word' && breaksBetween(lastCharacter(previous), firstOf(token), sets))
			) {
				group = { kind, pieces: [] };
				groups.push(group);
			}
			if (kind === 'break') continue;
			if (!sets || kind !== 'word') {
				group.pieces.push({ run, source, text: token });
				continue;
			}
			const [first, ...rest] = splitEastAsian(token, sets);
			if (first) group.pieces.push({ run, source, text: first });
			for (const text of rest) groups.push({ kind, pieces: [{ run, source, text }] });
		}
	}
	const merged = (left: Piece<T>[], right: Piece<T>[]): Piece<T>[] => {
		const result = left.map((piece) => ({ ...piece }));
		for (const piece of right) {
			const last = result.at(-1);
			if (last?.source === piece.source) last.text += piece.text;
			else result.push({ ...piece });
		}
		return result;
	};
	const width = (pieces: Piece<T>[]): number =>
		pieces.reduce((sum, piece) => {
			const advance = measure(piece.text, piece.run);
			return sum + (Number.isFinite(advance) && advance >= 0 ? advance : 0);
		}, 0);
	const result: T[][] = [];
	const lineWidth = () => (result.length ? maxWidth : (options.firstLineWidth ?? maxWidth));
	let line: Piece<T>[] = [];
	let spaces: Piece<T>[] = [];
	const flush = () => {
		result.push(line.map((piece) => ({ ...piece.run, text: piece.text })));
		line = [];
		spaces = [];
	};
	if (!wraps) {
		for (const { kind, pieces } of groups) {
			if (kind === 'break') flush();
			else if (kind === 'space') spaces = pieces;
			else {
				for (const piece of [...(line.length ? spaces : []), ...pieces]) {
					const last = line.at(-1);
					if (last?.source === piece.source) last.text += piece.text;
					else line.push({ ...piece });
				}
				spaces = [];
			}
		}
		flush();
		return result;
	}
	for (const group of groups) {
		if (group.kind === 'break') {
			flush();
			continue;
		}
		if (group.kind === 'space') {
			spaces = group.pieces;
			continue;
		}
		const separator = line.length ? spaces : [];
		const wordWidth = width(group.pieces);
		if (line.length && width(merged(line, [...separator, ...group.pieces])) > lineWidth()) flush();
		else line = merged(line, separator);
		spaces = [];
		if (options.breakWords && wordWidth > lineWidth()) {
			for (const piece of group.pieces) {
				for (const { segment } of graphemes.segment(piece.text)) {
					const next = { ...piece, text: segment };
					if (line.length && width(merged(line, [next])) > lineWidth()) flush();
					line = merged(line, [next]);
				}
			}
		} else line = merged(line, group.pieces);
	}
	flush();
	return result;
}
