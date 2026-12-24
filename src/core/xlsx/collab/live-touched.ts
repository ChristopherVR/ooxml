// What an adopted version wrote, by place, to tell which undo steps of the user it overlaps.
import type { CellRange } from '../address';
import type { SheetPart } from '../edit/history';

/** What others changed on one sheet, at the places it has now. */
export class TouchedSheet {
	readonly rows = new Set<number>();
	readonly parts = new Set<SheetPart>();
	readonly #cells = new Map<number, number[]>();
	#order: number[] | undefined;

	cell(row: number, col: number): void {
		const cols = this.#cells.get(row);
		if (cols) cols.push(col);
		else this.#cells.set(row, [col]);
		this.#order = undefined;
	}

	/** Whether a changed cell lies in `range`; `spend` is told the work done. */
	overlaps({ start, end }: CellRange, spend: (steps: number) => void): boolean {
		const order = (this.#order ??= [...this.#cells.keys()].sort((a, b) => a - b));
		let low = 0;
		let high = order.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (order[middle]! < start.row) low = middle + 1;
			else high = middle;
		}
		for (let i = low; i < order.length && order[i]! <= end.row; i++) {
			const cols = this.#cells.get(order[i]!)!;
			spend(cols.length);
			if (cols.some((col) => col >= start.col && col <= end.col)) return true;
		}
		return false;
	}
}
