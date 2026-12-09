import type { LayoutTable, LayoutTableRow } from './input';
import { cellParagraphs } from './table-cell-layout';
import type { RowLayout } from './table-layout';
import type { LayoutParagraphBox } from './result';

export interface TableKeepNext {
	wholeRow: boolean;
	trailsRow: boolean;
	cut(row: RowLayout, available: number, following: number, fresh: boolean): number;
}

/**
 * Keep chains within each cell. The row can also be linked to the next one, and only the first
 * paragraph of its first cell does that: Word 16 moves a row on with the next block when that
 * paragraph has `w:keepNext` (directly or by style), and ignores the property on the cell's later
 * paragraphs, its last one included, and in any other cell (modes 14 and 15; R-rangee-garder,
 * M-130 t35). `withinCells` false leaves out the chains between two paragraphs of one cell.
 */
export function tableKeepNext(
	source: LayoutTableRow,
	linkRows = true,
	withinCells = true,
): TableKeepNext | undefined {
	const cells = source.cells.map(cellParagraphs);
	const kept = new Set(
		cells.flatMap((cell, cellIndex) =>
			cell
				.filter((paragraph, index) =>
					index + 1 < cell.length ? paragraph.keepNext && withinCells : false,
				)
				.map((paragraph) => paragraph.id),
		),
	);
	const first = cells[0] ?? [];
	const linked = linkRows && !!first[0]?.keepNext;
	if (!kept.size && !linked) return undefined;
	return {
		wholeRow: linkRows && first.length > 0 && first.every((p) => kept.has(p.id)),
		trailsRow: linked,
		cut(row, available, following, fresh) {
			let cut = available;
			let prior: number;
			// Moving one cell's chain can put the cut inside a chain in another cell.
			do {
				prior = cut;
				for (const [index, cell] of row.cells.entries()) {
					const bottom = row.cellPadding?.[index]?.bottom ?? 0;
					cut = keepNextCellCut(cell, kept, cut, {
						bottom,
						following: row.heightPx + following,
						fresh,
					});
				}
				// The row goes on with the next block from its first paragraph.
				const lead = row.cells[0]?.[0];
				if (linked && lead) {
					const before = lead.yPx + (row.cellPadding?.[0]?.bottom ?? 0) + 1e-6;
					if (row.heightPx + following > cut + 1e-6 && before < cut - 1e-6 && !fresh) cut = before;
				}
			} while (cut < prior);
			return cut;
		},
	};
}

/** Cut before a keep-next chain whose following line cannot stay in this fragment. */
export function keepNextCellCut(
	cell: readonly LayoutParagraphBox[],
	kept: ReadonlySet<string>,
	available: number,
	{
		bottom = 0,
		following,
		fresh = false,
	}: { bottom?: number; following?: number; fresh?: boolean } = {},
): number {
	let cut = available;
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
					: following;
			const before = chainStart + bottom + 1e-6;
			if (
				end !== undefined &&
				end > cut + 1e-6 &&
				before < cut - 1e-6 &&
				!(fresh && chainStart === cell[0]?.yPx)
			)
				cut = before;
		} else chainStart = undefined;
	}
	return cut;
}

export function firstRowLine(row: RowLayout): number {
	let minimum = Infinity;
	for (const [index, cell] of row.cells.entries())
		for (const paragraph of cell) {
			const line = paragraph.lines[0];
			const bottom =
				row.borderBottomPx !== undefined
					? (row.cellPadding?.[index]?.bottom ?? 0) + (paragraph.tableFrameInsets?.bottom ?? 0)
					: 0;
			minimum = Math.min(
				minimum,
				paragraph.yPx + (line?.yPx ?? 0) + (line?.heightPx ?? 0) + bottom,
			);
		}
	return minimum;
}

export function rowStartHeight(source: LayoutTableRow, row: RowLayout): number {
	const first = firstRowLine(row);
	return source.cantSplit || !Number.isFinite(first)
		? row.heightPx
		: Math.max(first, row.mergedMinimum ? 0 : (row.minimumHeightPx ?? 0));
}

/** The rows that must start together, including the first non-keeping row reached by the chain. */
export function keptRowsHeight({
	table,
	start,
	first,
	rowKeeps,
	measureRow,
	headerCount = 0,
	followingHeight,
	stopBefore,
}: {
	table: LayoutTable;
	start: number;
	first: RowLayout;
	rowKeeps: readonly (TableKeepNext | undefined)[];
	measureRow: (row: LayoutTableRow) => RowLayout;
	headerCount?: number;
	followingHeight?: () => number;
	/** Ends the chain before row `index`, given the chain height and bottom border so far. */
	stopBefore?: (index: number, layout: RowLayout, height: number, borderBottom: number) => boolean;
}): number {
	let height = first.heightPx;
	let lastBorderBottom = first.borderBottomPx ?? 0;
	for (let index = start; index < table.rows.length; index++) {
		const keep = rowKeeps[index];
		if (index > start && !keep?.wholeRow && !(table.rows[index]?.cantSplit && keep?.trailsRow))
			break;
		const next = table.rows[index + 1];
		if (!next) return height + (followingHeight?.() ?? 0);
		const layout = measureRow(next);
		if (stopBefore?.(index + 1, layout, height, lastBorderBottom)) break;
		// A paginated floating table only needs to reach the start of a splittable follower.
		if (
			table.floating &&
			!next.cantSplit &&
			index + 1 >= headerCount &&
			!rowKeeps[index + 1]?.wholeRow
		)
			return height + Math.max(0, rowStartHeight(next, layout) - lastBorderBottom);
		height += layout.heightPx - lastBorderBottom;
		lastBorderBottom = layout.borderBottomPx ?? 0;
	}
	return height;
}
