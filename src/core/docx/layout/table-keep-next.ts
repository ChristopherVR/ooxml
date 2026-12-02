import type { LayoutTableRow } from './input';
import { cellParagraphs } from './table-cell-layout';
import type { RowLayout } from './table-layout';

export interface TableKeepNext {
	wholeRow: boolean;
	trailsRow: boolean;
	cut(row: RowLayout, available: number, following: number, fresh: boolean): number;
}

/** Keep chains within each cell. A chain can also link the cell's last paragraph to the next row. */
export function tableKeepNext(source: LayoutTableRow): TableKeepNext | undefined {
	const cells = source.cells.map(cellParagraphs);
	const kept = new Set(
		cells.flatMap((cell) => cell.filter((paragraph) => paragraph.keepNext).map((p) => p.id)),
	);
	if (!kept.size) return undefined;
	return {
		wholeRow: cells.some((cell) => cell.length > 0 && cell.every((p) => kept.has(p.id))),
		trailsRow: cells.some((cell) => cell.at(-1)?.keepNext),
		cut(row, available, following, fresh) {
			let cut = available;
			let prior: number;
			// Moving one cell's chain can put the cut inside a chain in another cell.
			do {
				prior = cut;
				for (const [index, cell] of row.cells.entries()) {
					const bottom = row.cellPadding?.[index]?.bottom ?? 0;
					let chainStart: number | undefined;
					for (const [position, box] of cell.entries()) {
						const next = cell[position + 1];
						if (kept.has(box.blockId)) {
							chainStart ??= box.yPx;
							const first = next?.lines[0];
							const end =
								next && first
									? next.yPx +
										first.yPx +
										first.heightPx +
										(next.tableFragmentBottomPx ?? next.tableFrameInsets?.bottom ?? 0) +
										bottom
									: row.heightPx + following;
							const before = chainStart + bottom + 1e-6;
							if (
								end > cut + 1e-6 &&
								before < cut - 1e-6 &&
								!(fresh && chainStart === cell[0]?.yPx)
							)
								cut = before;
						} else chainStart = undefined;
					}
				}
			} while (cut < prior);
			return cut;
		},
	};
}
