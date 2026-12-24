// Cells that are near each other, to offer them as one range.
import type { CellAddress, CellRange } from '../address';

/** Cells that are at most `gap` apart, together. */
export function clustered<T extends { at: CellAddress }>(cells: readonly T[], gap: number): T[][] {
	if (gap === Infinity) return [[...cells]];
	const byPlace = new Map(cells.map((cell) => [`${cell.at.row},${cell.at.col}`, cell]));
	const out: T[][] = [];
	for (const [place, first] of byPlace) {
		if (!byPlace.delete(place)) continue;
		const part = [first];
		for (const { at } of part)
			for (let row = at.row - gap; row <= at.row + gap; row++)
				for (let col = at.col - gap; col <= at.col + gap; col++) {
					const next = byPlace.get(`${row},${col}`);
					if (!next) continue;
					byPlace.delete(`${row},${col}`);
					part.push(next);
				}
		out.push(part);
	}
	return out;
}

const least = (values: readonly number[]) => values.reduce((a, b) => Math.min(a, b), Infinity);
const most = (values: readonly number[]) => values.reduce((a, b) => Math.max(a, b), 0);

/** The range that holds all of the cells. */
export function rangeOf(cells: readonly { at: CellAddress }[]): CellRange {
	const rows = cells.map(({ at }) => at.row);
	const cols = cells.map(({ at }) => at.col);
	return {
		start: { row: least(rows), col: least(cols) },
		end: { row: most(rows), col: most(cols) },
	};
}
