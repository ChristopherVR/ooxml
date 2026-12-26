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
	}: {
		widowParagraphs: ReadonlySet<string>;
		keepNextParagraphs: ReadonlySet<string>;
		atColumnTop: boolean;
	},
): MergeCarry[] {
	const carries: MergeCarry[] = [];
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
			// With cell spacing every fragment closes its cells above the gap and the table's border.
			if (last.spacing) closingBorderPx = spacedClosingPx(last.spacing);
			if (!boxes?.length) return;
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
			});
		});
	});
	return carries;
}

/**
 * Puts carried merge text at the top of its column in the first row after the break, and grows
 * the merge's last row there when the text needs more than the rows give. Returns the carries
 * still waiting for that last row.
 */
export function placeMergeCarry(
	placed: RowLayout,
	carries: MergeCarry[],
): { layout: RowLayout; pending: MergeCarry[] } {
	let layout = placed;
	const pending: MergeCarry[] = [];
	for (const carry of carries) {
		const index = layout.geometry.findIndex((item) => sameColumn(item, carry.xPx, carry.originId));
		if (index < 0) continue;
		const cells = [...layout.cells];
		const geometry = [...layout.geometry];
		let { heightPx } = layout;
		if (carry.needPx === undefined) {
			const topPx = layout.spacing ? (layout.cellPadding?.[index]?.top ?? 0) : carry.topPx;
			const boxes = carry.boxes.map((box) => ({ ...box, yPx: box.yPx + topPx }));
			const bottom = cellContentBottom(boxes, layout.cellPadding?.[index]?.bottom ?? 0);
			cells[index] = boxes;
			const {
				mergeRows: _rows,
				mergeContinuation: _continuation,
				// A vertical merge's continuation starts at the top, like a split row's tail.
				verticalAlign: _align,
				...cell
			} = geometry[index]!;
			geometry[index] = {
				...cell,
				...(cell.mergeEdges?.top && !layout.spacing
					? { borders: { ...cell.borders, top: cell.mergeEdges.top } }
					: {}),
				contentHeightPx: bottom,
				...(carry.rowsLeft > 1 ? { mergeRows: carry.rowsLeft } : {}),
			};
			carry.needPx = bottom;
		}
		// The merge's last row grows to hold the rest of its text.
		if (carry.rowsLeft <= 1) heightPx = Math.max(heightPx, carry.needPx);
		else
			pending.push({
				...carry,
				rowsLeft: carry.rowsLeft - 1,
				needPx: carry.needPx - heightPx + (layout.spacing ? (layout.borderBottomPx ?? 0) : 0),
			});
		layout = { ...layout, cells, geometry, heightPx };
	}
	return { layout, pending };
}
