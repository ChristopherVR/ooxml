import type { LayoutTable, LayoutTableRow } from './input';
import { cellParagraphs } from './table-cell-layout';
import type { RowLayout } from './table-layout';
import type { LayoutParagraphBox } from './result';

export interface TableKeepNext {
	wholeRow: boolean;
	trailsRow: boolean;
	cut(row: RowLayout, available: number, following: number, fresh: boolean): number;
	/**
	 * Per-cell cuts for a row that has to split anyway, when every cell keeps some of its content
	 * on the page: each chain moves on in its own cell and the other cells fill to the page end, as
	 * Word's widow control does (`widowControlCellCuts`). `undefined` when no chain moves or when a
	 * cell with content would keep none, where the row is cut at one height ({@link cut}).
	 */
	cellCuts(
		row: RowLayout,
		available: number,
		following: number,
		fresh: boolean,
	): number[] | undefined;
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
	// A first cell that starts a vertical merge lays its paragraphs over the rows it spans, so they
	// do not tie this row to the next one whole; only the kept set (its in-cell chains from mode 15
	// on) does, as before R-keepnext-tableau-36.
	const merged = (source.cells[0]?.rowSpan ?? 1) > 1;
	const linked = linkRows && !!first[0]?.keepNext;
	if (!kept.size && !linked) return undefined;
	return {
		// Word links the whole row to the next when every paragraph of its first cell has
		// `w:keepNext`, even in the modes whose row cuts ignore the chains inside a cell (mode 14,
		// R-keepnext-tableau-36: the three rows move to the next page together).
		wholeRow:
			linkRows && first.length > 0 && first.every((p) => (merged ? kept.has(p.id) : p.keepNext)),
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
		cellCuts(row, available, following, fresh) {
			const cuts = row.cells.map((cell, index) =>
				keepNextCellCut(cell, kept, available, {
					bottom: row.cellPadding?.[index]?.bottom ?? 0,
					following: row.heightPx + following,
					fresh,
				}),
			);
			if (cuts.every((cut) => cut >= available)) return undefined;
			const keepsContent = row.cells.every((cell, index) => {
				const first = cell[0];
				if (!first) return true;
				const line = first.lines[0];
				const bottom = row.cellPadding?.[index]?.bottom ?? 0;
				return first.yPx + (line ? line.yPx + line.heightPx : 0) + bottom <= cuts[index]! + 1e-6;
			});
			return keepsContent ? cuts : undefined;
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
