// The text Review > Spelling walks: the worksheet's text constants in row-major order, split into
// words, and the replacement of one word of a cell's text.
import type { CellAddress } from '../address';
import type { Worksheet } from '../model';

export interface SpellingToken {
	word: string;
	/** Offset of the word in the cell's text. */
	start: number;
}

export interface SpellingTarget {
	at: CellAddress;
	text: string;
	tokens: SpellingToken[];
}

const WORD = /[\p{L}\p{M}][\p{L}\p{M}\p{N}'’]*/gu;
const SKIP = /^(https?:\/\/|www\.|mailto:)|@/iu;

/** The words of `text` worth checking: letters only, two or more, no URLs or addresses. */
export function spellingTokens(text: string): SpellingToken[] {
	if (SKIP.test(text.trim())) return [];
	const out: SpellingToken[] = [];
	for (const match of text.matchAll(WORD)) {
		const word = match[0].replace(/['’]+$/u, '');
		if (word.length >= 2 && !/^\p{Lu}+$/u.test(word)) out.push({ word, start: match.index });
	}
	return out;
}

/**
 * The text constants of `sheet` from `from` (row-major), at most `maxCells` of them. Formula
 * results are not text the user typed, so formulas are skipped; cells with rich text are counted
 * in `skipped`.
 */
export function spellingTargets(
	sheet: Worksheet,
	options: { from?: CellAddress; maxCells?: number } = {},
): { targets: SpellingTarget[]; skipped: number } {
	const { from, maxCells = 20_000 } = options;
	const targets: SpellingTarget[] = [];
	let skipped = 0;
	for (const row of [...sheet.rows.keys()].sort((a, b) => a - b)) {
		if (from && row < from.row) continue;
		const cells = sheet.rows.get(row);
		if (!cells) continue;
		for (const col of [...cells.keys()].sort((a, b) => a - b)) {
			if (from && row === from.row && col < from.col) continue;
			const cell = cells.get(col);
			if (!cell || cell.formula !== undefined || typeof cell.value !== 'string') continue;
			const tokens = spellingTokens(cell.value);
			if (!tokens.length) continue;
			// Mixed formatting would be lost by a change, so such cells are counted, not walked.
			if (cell.richText?.length) {
				skipped++;
				continue;
			}
			targets.push({ at: { row, col }, text: cell.value, tokens });
			if (targets.length >= maxCells) return { targets, skipped };
		}
	}
	return { targets, skipped };
}

/** `text` with the word at `start` (as long as `word`) replaced. */
export function replaceWordAt(text: string, start: number, word: string, to: string): string {
	return text.slice(0, start) + to + text.slice(start + word.length);
}
