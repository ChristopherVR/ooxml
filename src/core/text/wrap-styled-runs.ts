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

/** A run on one line longer than this is measured by the text it gains, not from its start. */
const WHOLE_MEASURE_CHARACTERS = 256;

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

/** Adjacent runs were segmented separately. A new run may start with a combining mark. */
function breaksAcrossRuns(previous: string, token: string, sets: KinsokuSets): boolean {
	const before = lastCharacter(previous);
	const after = firstOf(token);
	return (
		breaksBetween(before, after, sets) &&
		graphemes.segment(before + after).containing(before.length)?.index === before.length
	);
}

/** The pieces of an unspaced token that a line may end between. */
function splitEastAsian(token: string, sets: KinsokuSets): string[] {
	if (!Array.from(token).some(isEastAsianChar)) return [token];
	const parts: string[] = [];
	let start = 0;
	let previous = '';
	for (const { segment, index } of graphemes.segment(token)) {
		if (previous && breaksBetween(lastCharacter(previous), segment, sets)) {
			parts.push(token.slice(start, index));
			start = index;
		}
		previous = segment;
	}
	return [...parts, token.slice(start)];
}

/**
 * A grapheme may cross a change of formatting. Segment the whole word, then retain
 * the pieces of each grapheme so they travel to the next line together.
 */
function* wordGraphemes<T>(pieces: Piece<T>[]): Generator<Piece<T>[]> {
	const word = pieces.length === 1 ? pieces[0]!.text : pieces.map((piece) => piece.text).join('');
	let pieceIndex = 0;
	let pieceStart = 0;
	for (const { segment, index } of graphemes.segment(word)) {
		const end = index + segment.length;
		const next: Piece<T>[] = [];
		let at = index;
		while (at < end) {
			const piece = pieces[pieceIndex]!;
			const pieceEnd = pieceStart + piece.text.length;
			const to = Math.min(end, pieceEnd);
			next.push({ ...piece, text: piece.text.slice(at - pieceStart, to - pieceStart) });
			at = to;
			if (at === pieceEnd) {
				pieceIndex++;
				pieceStart = pieceEnd;
			}
		}
		yield next;
	}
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
	// Unwrapped text needs no widths.
	const wraps = maxWidth !== Infinity || (options.firstLineWidth ?? maxWidth) !== Infinity;
	const { eastAsianBreaks } = options;
	const separators = options.breakAfterHyphen
		? /(\r\n|[\r\n]|[ \t]+)|(?<=-)/u
		: /(\r\n|[\r\n]|[ \t]+)/u;
	for (const [source, run] of runs.entries()) {
		const sets = wraps ? eastAsianBreaks?.(run) : undefined;
		for (const token of run.text.split(separators).filter(Boolean)) {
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
				(sets && kind === 'word' && breaksAcrossRuns(previous, token, sets))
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
	const result: T[][] = [];
	const lineWidth = () => (result.length ? maxWidth : (options.firstLineWidth ?? maxWidth));
	const line = new StyledLine(measure);
	let spaces: Piece<T>[] = [];
	const flush = () => {
		result.push(line.take());
		spaces = [];
	};
	if (!wraps) {
		for (const { kind, pieces } of groups) {
			if (kind === 'break') flush();
			else if (kind === 'space') spaces = pieces;
			else {
				line.append([...(line.empty ? [] : spaces), ...pieces]);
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
		let next = line.empty ? group.pieces : [...spaces, ...group.pieces];
		let widths = line.with(next);
		spaces = [];
		if (!line.empty && widths.total > lineWidth()) {
			flush();
			next = group.pieces;
			widths = line.with(next);
		}
		if (!options.breakWords || widths.total <= lineWidth()) {
			line.append(next, widths);
			continue;
		}
		for (const cluster of wordGraphemes(group.pieces)) {
			let extended = line.with(cluster);
			if (!line.empty && extended.total > lineWidth()) {
				flush();
				extended = line.with(cluster);
			}
			line.append(cluster, extended);
		}
	}
	flush();
	return result;
}

/** The width of a line: its last run, which more text can still join, and everything before it. */
interface LineWidths {
	before: number;
	last: number;
	total: number;
}

/**
 * The line being filled, with a running width so that a long one is not measured from its start.
 * `#tail` is its last character, kept apart: reading it from a growing string would copy the string.
 * `with` gives the widths the line would have with `pieces` at its end; `take` gives the finished line,
 * and the next one starts empty.
 */
class StyledLine<T extends { text: string }> {
	#pieces: Piece<T>[] = [];
	#widths: LineWidths = { before: 0, last: 0, total: 0 };
	#tail = '';
	readonly #measure: (text: string, run: T) => number;

	constructor(measure: (text: string, run: T) => number) {
		this.#measure = (text, run) => {
			const advance = measure(text, run);
			return Number.isFinite(advance) && advance >= 0 ? advance : 0;
		};
	}

	get empty(): boolean {
		return !this.#pieces.length;
	}

	with(pieces: readonly Piece<T>[]): LineWidths {
		let { before, last } = this.#widths;
		const end = this.#pieces.at(-1);
		let source = end?.source;
		let text = end?.text ?? '';
		let tail = this.#tail;
		for (const piece of pieces) {
			if (piece.source === source) {
				last = this.#joined(text, last, tail, piece);
				text += piece.text;
			} else {
				before += last;
				last = this.#measure(piece.text, piece.run);
				({ source, text } = piece);
			}
			tail = lastCharacter(piece.text);
		}
		return { before, last, total: before + last };
	}

	#joined(text: string, width: number, tail: string, { text: added, run }: Piece<T>): number {
		// Full-width characters neither kern nor join, so their advances add up.
		const separate = isEastAsianChar(tail) && isEastAsianChar(firstOf(added));
		if (!separate && text.length < WHOLE_MEASURE_CHARACTERS)
			return this.#measure(text + added, run);
		return width + Math.max(0, this.#measure(tail + added, run) - this.#measure(tail, run));
	}

	append(pieces: readonly Piece<T>[], widths?: LineWidths): void {
		for (const piece of pieces) {
			const last = this.#pieces.at(-1);
			if (last?.source === piece.source) last.text += piece.text;
			else this.#pieces.push({ ...piece });
			this.#tail = lastCharacter(piece.text);
		}
		if (widths) this.#widths = widths;
	}

	take(): T[] {
		const line = this.#pieces.map(({ run, text }) => ({ ...run, text }));
		this.#pieces = [];
		this.#widths = { before: 0, last: 0, total: 0 };
		this.#tail = '';
		return line;
	}
}
