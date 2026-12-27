// The parts of a line in the order they are shown, for whoever draws text part by part (the PDF
// writers and the slide SVG). Apart from `bidi-runs.ts`, which the Word editor loads as it opens.
import { bidiVisualOrder, type BidiDirection } from './bidi';
import { bidiLevels } from './bidi-levels';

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
