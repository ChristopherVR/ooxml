import { reservedBorderPx } from './border-reserve';
import { cellContentBottom } from './table-content';
import type { LayoutCellGeometry, LayoutParagraphBox, LayoutTableRowBox } from './result';
import type { RowLayout } from './table-layout';
import { keepNextCellCut } from './table-keep-next';
import { splitCellAtHeight } from './table-row-split';
import { spacedClosingPx } from './table-cell-spacing';
import { paragraphWidowCut } from './table-widow-cuts';

/** The text of a vertical merge that did not fit above a page or column break. */
export interface MergeCarry {
	xPx: number;
	/** The merged cell, whose place in the grid can differ between rows with other cell spacing. */
	originId?: string;
	boxes: LayoutParagraphBox[];
	/** The merge's rows still to come, counting a split row's continuation. */
	rowsLeft: number;
	/** Where the merge's text started in its cell (the top margin and border). */
	topPx: number;
	/** The space after the merge's last paragraph. */
	spaceAfterPx: number;
	/** Height the carried text still needs below the rows placed so far (set once placed). */
	needPx?: number;
}

const sameColumn = (geometry: LayoutCellGeometry, xPx: number, originId?: string) =>
	Math.abs(geometry.xPx - xPx) < 0.5 ||
	(originId !== undefined && geometry.mergeOriginId === originId);

/**
 * Word lays a vertical merge's text down through the rows it spans; at a break the lines below
 * the last of those rows on the page go on in the merge's next row, and the cut closes and
 * reopens the merged cell's borders (measured, `table-word-layout` p07, p08, p32-p34). Cuts each
 * merge in the fragment at its last row there and returns the text that continues.
 * `rowContinues` says the fragment's last row split.
 */
export function cutMergedText(
	rows: LayoutTableRowBox[],
	rowContinues: boolean,
	{
		widowParagraphs,
		keepNextParagraphs,
		atColumnTop,
		grownRow,
	}: {
		widowParagraphs: ReadonlySet<string>;
		keepNextParagraphs: ReadonlySet<string>;
		atColumnTop: boolean;
		/** The row that splits is as high as it is for the text of a merge alone. */
		grownRow: boolean;
	},
): MergeCarry[] {
	const carries: MergeCarry[] = [];
	let grownBottomPx: number | undefined;
	rows.forEach((row, index) => {
		if (row.repeated) return;
		row.geometry?.forEach((geometry, cellIndex) => {
			const count = geometry.mergeRows ?? 1;
			const boxes = row.cells[cellIndex];
			if (count < 2) return;
			const covered = rows.slice(index, index + count);
			const continues = rowContinues && index + count >= rows.length;
			if (covered.length === count && !continues) return;
			const last = covered.at(-1)!;
			// Cut between two of its rows, the merge closes with its bottom border on this page,
			// and Word keeps that border's width free below the last line it keeps here.
			let closingBorderPx = 0;
			if (covered.length < count) {
				geometry.mergeRows = covered.length;
				const edge = last.geometry?.find((item) => sameColumn(item, geometry.xPx));
				if (edge?.mergeEdges?.bottom)
					edge.borders = { ...edge.borders, bottom: edge.mergeEdges.bottom };
				closingBorderPx = reservedBorderPx(edge?.borders?.bottom);
			}
			// So does the row that splits at the merge's end.
			else if (!last.spacing)
				closingBorderPx = Math.max(
					0,
					...(last.geometry ?? []).map((item) => reservedBorderPx(item.borders?.bottom)),
				);
			// With cell spacing every fragment closes its cells above the gap and the table's border.
			if (last.spacing) closingBorderPx = spacedClosingPx(last.spacing);
			if (!boxes?.length) return;
			// The text keeps that row's bottom margin above the cut (`__fixtures__/table-page-end`).
			if (!last.spacing) closingBorderPx += last.marginBottomPx ?? 0;
			const available = last.yPx + last.heightPx - row.yPx - closingBorderPx;
			const cut = keepNextParagraphs.size
				? keepNextCellCut(boxes, keepNextParagraphs, available, {
						fresh: atColumnTop && row.yPx === 0,
					})
				: available;
			let paragraphCuts: Map<string, number> | undefined;
			for (const box of boxes) {
				if (!widowParagraphs.has(box.blockId)) continue;
				const widowCut = paragraphWidowCut(box, cut);
				if (widowCut !== undefined) (paragraphCuts ??= new Map()).set(box.blockId, widowCut);
			}
			const { before, after } = splitCellAtHeight(boxes, cut, 0, paragraphCuts);
			if (!after.length) return;
			row.cells[cellIndex] = before;
			geometry.contentHeightPx = cellContentBottom(before, 0);
			if (continues && grownRow && !last.spacing)
				grownBottomPx = Math.max(
					grownBottomPx ?? 0,
					row.yPx + geometry.contentHeightPx + closingBorderPx,
				);
			// When the last row itself splits, the merge is full rather than short enough
			// to centre. Slack after its last fitting line belongs at the bottom (#801).
			if (continues && covered.length === count && geometry.verticalAlign === 'center')
				geometry.verticalAlign = 'top';
			const first = boxes[0]!;
			carries.push({
				xPx: geometry.xPx,
				...(geometry.mergeOriginId ? { originId: geometry.mergeOriginId } : {}),
				boxes: after,
				rowsLeft: count - covered.length + (continues ? 1 : 0),
				topPx: first.yPx - (first.spaceBeforePx ?? 0),
				spaceAfterPx: geometry.mergeEnd?.spaceAfterPx ?? 0,
			});
		});
	});
	if (grownBottomPx !== undefined) closeGrownRow(rows.at(-1)!, grownBottomPx);
	return carries;
}

/** Ends a row that grew for a merge below the last line of the merge that the page keeps. */
function closeGrownRow(row: LayoutTableRowBox, bottomPx: number): void {
	const own = (row.geometry ?? [])
		.filter((cell) => !cell.mergeContinuation && !cell.mergeRows)
		.map((cell) => cell.contentHeightPx);
	row.heightPx = Math.min(row.heightPx, Math.max(bottomPx - row.yPx, ...own));
	for (const cell of row.geometry ?? [])
		if (cell.alignmentHeightPx !== undefined) cell.alignmentHeightPx = row.heightPx;
}

/**
 * Puts carried merge text at the top of its column in the first row after the break, and grows
 * the merge's last row there when the text needs more than the rows give. Returns the carries
 * still waiting for that last row.
 */
export function placeMergeCarry(
	placed: RowLayout,
	carries: readonly MergeCarry[],
): { layout: RowLayout; pending: MergeCarry[] } {
	let layout = placed;
	const pending: MergeCarry[] = [];
	// Rows overlap by this border, which each was laid out with.
	const borderPx = placed.borderBottomPx ?? 0;
	// What the last row of a merge keeps clear below its text.
	const closingPx = placed.spacing ? 0 : borderPx + (placed.marginBottomPx ?? 0);
	for (const carry of carries) {
		const index = layout.geometry.findIndex((item) => sameColumn(item, carry.xPx, carry.originId));
		if (index < 0) continue;
		let { needPx } = carry;
		if (needPx === undefined) {
			layout = withCarriedText(carry.rowsLeft > 1 ? layout : ungrownRow(layout), carry, index);
			needPx = layout.geometry[index]!.contentHeightPx;
			if (carry.rowsLeft <= 1)
				layout = { ...layout, heightPx: Math.max(layout.heightPx, needPx + closingPx) };
		} else if (carry.rowsLeft <= 1 && needPx + closingPx > layout.heightPx + 1e-6) {
			const heightPx = needPx + closingPx;
			layout = { ...layout, heightPx, minimumHeightPx: heightPx, mergedMinimum: true };
		}
		if (carry.rowsLeft > 1)
			pending.push({
				...carry,
				rowsLeft: carry.rowsLeft - 1,
				needPx: needPx - layout.heightPx + borderPx,
			});
	}
	return { layout, pending };
}

/** A row at the height of its own cells: the merge that it grew for goes on in the row itself. */
function ungrownRow(layout: RowLayout): RowLayout {
	if (!layout.mergedMinimum || layout.spacing) return layout;
	const { minimumHeightPx: _grown, mergedMinimum: _merged, ownMinimumHeightPx, ...row } = layout;
	const contents = layout.geometry.map((cell, at) =>
		Math.max(
			cell.contentHeightPx,
			cellContentBottom(layout.cells[at] ?? [], layout.cellPadding?.[at]?.bottom ?? 0) +
				(layout.trailingPx?.[at] ?? 0),
		),
	);
	return {
		...row,
		heightPx: Math.max(ownMinimumHeightPx ?? 0, ...contents),
		...(ownMinimumHeightPx ? { minimumHeightPx: ownMinimumHeightPx } : {}),
	};
}

/** A row with the carried text of a merge in one of its cells, below the top margin of the row. */
function withCarriedText(layout: RowLayout, carry: MergeCarry, index: number): RowLayout {
	const padding = layout.cellPadding?.[index];
	const topPx = padding?.top ?? carry.topPx;
	const boxes = carry.boxes.map((box) => ({ ...box, yPx: box.yPx + topPx }));
	const {
		mergeRows: _rows,
		mergeContinuation: _continuation,
		// A vertical merge's continuation starts at the top, like a split row's tail.
		verticalAlign: _align,
		...cell
	} = layout.geometry[index]!;
	const geometry = [...layout.geometry];
	geometry[index] = {
		...cell,
		...(cell.mergeEdges?.top && !layout.spacing
			? { borders: { ...cell.borders, top: cell.mergeEdges.top } }
			: {}),
		contentHeightPx:
			cellContentBottom(boxes, layout.spacing ? (padding?.bottom ?? 0) : 0) + carry.spaceAfterPx,
		...(carry.rowsLeft > 1
			? {
					mergeRows: carry.rowsLeft,
					mergeEnd: { spaceAfterPx: carry.spaceAfterPx, marginPx: 0 },
				}
			: {}),
	};
	return {
		...layout,
		cells: layout.cells.map((cell, at) => (at === index ? boxes : cell)),
		geometry,
		...(carry.spaceAfterPx
			? {
					trailingPx: layout.cells.map((_, at) =>
						at === index ? carry.spaceAfterPx : (layout.trailingPx?.[at] ?? 0),
					),
				}
			: {}),
	};
}
