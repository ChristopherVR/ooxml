import { normalizeRange, type CellRange } from './address';
import { getCell } from './cells';
import type { Worksheet } from './model';

/**
 * A simplified version of Excel's header guess for sort and tables: the first row is a header
 * when it holds text and nothing but text (blanks allowed).
 */
export function guessHeader(ws: Worksheet, range: CellRange): boolean {
	const r = normalizeRange(range);
	if (r.end.row <= r.start.row) return false;
	let anyText = false;
	for (let col = r.start.col; col <= r.end.col; col++) {
		const head = getCell(ws, r.start.row, col)?.value;
		if (head !== null && head !== undefined && typeof head !== 'string') return false;
		if (typeof head === 'string' && head !== '') anyText = true;
	}
	return anyText;
}
