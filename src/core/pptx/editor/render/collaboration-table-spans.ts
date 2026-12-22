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

/** The texts in cells that a merged one hides. */
export const hiddenTexts = (rows: Rows): string[] =>
	rows.flatMap((row) =>
		(row.cells ?? []).flatMap((cell) =>
			isCovered(cell) && typeof cell.text === 'string' && cell.text !== '' ? [cell.text] : [],
		),
	);
