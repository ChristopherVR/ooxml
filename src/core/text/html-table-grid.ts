/** HTML cells start at the next free column. A rowspan of zero extends
 * through the current row group, and no span crosses a group boundary. */
export interface HtmlGridCell<T> {
	cell: T;
	column: number;
	colSpan: number;
	rowSpan: number;
}

export interface HtmlGrid<T> {
	columns: number;
	rows: HtmlGridCell<T>[][];
}

export function htmlSpan(raw: string | undefined, max: number, zero = false): number {
	const value = Number.parseInt(raw ?? '', 10);
	if (zero && value === 0) return 0;
	return Number.isFinite(value) ? Math.min(max, Math.max(1, value)) : 1;
}

/** Only origins are allocated. Callers decide whether to draw one tall
 * cell or write explicit continuation cells. Reject an over-wide grid as
 * a whole so the caller can keep the overflow content in another layout. */
export function htmlTableGrid<T>(
	rows: readonly (readonly T[])[],
	group: (row: number) => number,
	spans: (cell: T) => { colSpan: number; rowSpan: number },
	maxColumns: number,
): HtmlGrid<T> | undefined {
	const occupied = new Array<number>(maxColumns).fill(0);
	const grid: HtmlGrid<T> = { columns: 0, rows: [] };
	let end = 0;
	for (const [index, row] of rows.entries()) {
		if (index === end) {
			const id = group(index);
			end++;
			while (end < rows.length && group(end) === id) end++;
		}
		const items: HtmlGridCell<T>[] = [];
		let column = 0;
		for (const cell of row) {
			const size = spans(cell);
			const colSpan = Math.trunc(size.colSpan);
			const rowSpan = Math.min(
				end - index,
				size.rowSpan === 0 ? end - index : Math.trunc(size.rowSpan),
			);
			if (!(colSpan > 0 && rowSpan > 0)) return;
			let free = 0;
			while (free < colSpan) {
				if (column + free >= maxColumns) return;
				if (occupied[column + free]! > index) {
					column += free + 1;
					free = 0;
				} else free++;
			}
			items.push({ cell, column, colSpan, rowSpan });
			occupied.fill(index + rowSpan, column, column + colSpan);
			column += colSpan;
		}
		grid.columns = Math.max(grid.columns, column);
		grid.rows.push(items);
	}
	return grid;
}
