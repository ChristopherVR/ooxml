// The runs of a paragraph for the Unicode Bidirectional Algorithm (UAX #9): `w:dir`, `w:bdo` and
// run-level right-to-left flags put around the text that `bidi-levels.ts` resolves.
import type { BidiControl, BidiDirection, BidiFragmentInput } from './bidi';
import { bidiVisualOrder } from './bidi';
import { bidiLevels } from './bidi-levels';

const RTL_RUN: readonly BidiControl[] = [{ kind: 'dir', direction: 'rtl' }];
const CONTROL_CHARACTERS = {
	dir: { ltr: '\u202a', rtl: '\u202b' },
	bdo: { ltr: '\u202d', rtl: '\u202e' },
} as const;

/**
 * The UAX #9 levels of `runs`, the text of one paragraph: `levels` for each UTF-16 unit of them and
 * the controls put around them, and where each run starts in it. `w:dir` and `w:bdo` are the
 * embeddings and overrides of the algorithm; a right-to-left run without them is embedded too.
 */
export function resolveBidiRuns(
	runs: readonly BidiFragmentInput[],
	baseDirection: BidiDirection = 'ltr',
): { levels: Uint8Array; starts: number[] } {
	let text = '';
	let open: readonly BidiControl[] = [];
	const starts = runs.map((run) => {
		const controls = run.bidiControls?.length
			? run.bidiControls
			: run.rtl && baseDirection === 'ltr'
				? RTL_RUN
				: [];
		let same = 0;
		while (
			same < Math.min(open.length, controls.length) &&
			open[same]!.kind === controls[same]!.kind &&
			open[same]!.direction === controls[same]!.direction
		)
			same++;
		text += '\u202c'.repeat(open.length - same);
		for (const { kind, direction } of controls.slice(same))
			text += CONTROL_CHARACTERS[kind][direction];
		open = controls;
		const start = text.length;
		text += run.text;
		return start;
	});
	return { levels: bidiLevels(text, baseDirection), starts };
}

/** The level of the first letter or digit of `text`, whose levels start at `at`, else of its start. */
export const leadingLevel = (levels: Uint8Array, at: number, text: string): number | undefined =>
	levels[at + Math.max(0, text.search(/[\p{L}\p{N}]/u))];

/** The levels of `text` for a layout that shows its line breaks: each line is a paragraph. */
export function textLevels(text: string, base: BidiDirection): Uint8Array {
	const levels = new Uint8Array(text.length);
	for (const { 0: line, index } of text.matchAll(/[^\r\n]+/gu))
		levels.set(bidiLevels(line, base), index);
	return levels;
}

/** A part of a line, and where it starts in the text whose levels are known. */
export interface TextPiece {
	text: string;
	at: number;
}

/** The pieces of a line in the order they are shown, split where the direction changes. */
export function visualPieces<T extends TextPiece>(
	line: readonly T[],
	levels: Uint8Array,
): (T & { rtl: boolean })[] {
	const parts: { level: number; piece: T & { rtl: boolean } }[] = [];
	for (const piece of line) {
		for (let from = 0; from < piece.text.length;) {
			const level = levels[piece.at + from] ?? 0;
			let to = from + 1;
			while (to < piece.text.length && levels[piece.at + to] === level) to++;
			const text = piece.text.slice(from, to);
			parts.push({ level, piece: { ...piece, text, at: piece.at + from, rtl: level % 2 === 1 } });
			from = to;
		}
	}
	return bidiVisualOrder(parts.map(({ level }) => level)).map((index) => parts[index]!.piece);
}
