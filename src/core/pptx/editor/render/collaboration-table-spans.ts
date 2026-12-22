/** Whether the merged cells of a table fit together (see collaboration-rebase-grid.ts). */

interface Cell {
	text?: unknown;
	gridSpan?: unknown;
	rowSpan?: unknown;
	hMerge?: unknown;
	vMerge?: unknown;
}
type Rows = readonly { cells?: readonly Cell[] }[];

const spanOf = (value: unknown): number => (typeof value === 'number' && value > 1 ? value : 1);
const isCovered = (cell: Cell): boolean => Boolean(cell.hMerge) || Boolean(cell.vMerge);

/** Every span covers cells marked as its continuation, and every such cell is covered once. */
export function spansFit(rows: Rows): boolean {
	const covered = rows.map(() => new Set<number>());
	for (const [top, row] of rows.entries()) {
		for (const [left, cell] of (row.cells ?? []).entries()) {
			if (isCovered(cell)) {
				if (!covered[top]!.has(left)) {
					return false;
				}
				continue;
			}
			if (covered[top]!.has(left)) {
				return false;
			}
			const [bottom, right] = [top + spanOf(cell.rowSpan), left + spanOf(cell.gridSpan)];
			if (bottom > rows.length || right > (row.cells?.length ?? 0)) {
				return false;
			}
			for (let y = top; y < bottom; y++) {
				for (let x = left; x < right; x++) {
					const part = rows[y]!.cells?.[x];
					if (y === top && x === left) {
						continue;
					}
					if (
						!part ||
						covered[y]!.has(x) ||
						(y === top && !part.hMerge) ||
						(x === left && !part.vMerge) ||
						!isCovered(part)
					) {
						return false;
					}
					covered[y]!.add(x);
				}
			}
		}
	}
	return true;
}

const textOf = (cell: Cell): string => (typeof cell.text === 'string' ? cell.text : '');
const isJoined = (cell: Cell, base: Cell): boolean =>
	(['gridSpan', 'rowSpan', 'hMerge', 'vMerge'] as const).some(
		(key) => (cell[key] ?? false) !== (base[key] ?? false),
	);

/**
 * Whether two people's changes to one cell cannot both be kept: one merged it with others, which
 * moves its text into the first of them, and the other typed something else in it.
 */
export function losesTyping(base: unknown, one: unknown, other: unknown): boolean {
	const cells = [base, one, other].map((cell) => (cell ?? {}) as Cell) as [Cell, Cell, Cell];
	const [old] = cells;
	const isTyped = (cell: Cell): boolean => textOf(cell) !== textOf(old);
	return [[cells[1], cells[2]] as const, [cells[2], cells[1]] as const].some(
		([joined, typed]) =>
			isJoined(joined, old) &&
			!isJoined(typed, old) &&
			isTyped(typed) &&
			textOf(typed) !== textOf(joined) &&
			(isTyped(joined) || isCovered(joined)),
	);
}
