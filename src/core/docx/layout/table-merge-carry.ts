import { reservedBorderPx } from './border-reserve';
import { cellContentBottom } from './table-content';
import type { LayoutTableRow } from './input';
import type { LayoutCellGeometry, LayoutParagraphBox, LayoutTableRowBox } from './result';
import type { RowLayout } from './table-layout';
import { keepNextCellCut } from './table-keep-next';
import { splitCellAtHeight } from './table-row-split';
import { spacedClosingPx } from './table-cell-spacing';
import { mergeClosingPx, mergeTextPx } from './table-merged-rows';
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
}

/** The cell of a row that continues a merge: columns without a width share their place. */
function mergedCellIndex(
	cells: readonly LayoutCellGeometry[],
	{ xPx, originId }: Pick<MergeCarry, 'xPx' | 'originId'>,
): number {
	const own = originId ? cells.findIndex((cell) => cell.mergeOriginId === originId) : -1;
	return own < 0 ? cells.findIndex((cell) => Math.abs(cell.xPx - xPx) < 0.5) : own;
}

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
		grownFromPx,
	}: {
		widowParagraphs: ReadonlySet<string>;
		keepNextParagraphs: ReadonlySet<string>;
		atColumnTop: boolean;
		/** The minimum height of the row that splits, when it is higher for the text of a merge alone. */
		grownFromPx: number | undefined;
	},
): MergeCarry[] {
	const carries: MergeCarry[] = [];
	let grownBottomPx: number | undefined;
	const cutMerges = (endingHere: boolean) =>
		rows.forEach((row, index) => {
			if (row.repeated) return;
			row.geometry?.forEach((geometry, cellIndex) => {
				const count = geometry.mergeRows ?? 1;
				const boxes = row.cells[cellIndex];
				if (count < 2 || (rowContinues && index + count === rows.length) !== endingHere) return;
				const covered = rows.slice(index, index + count);
				const continues = rowContinues && index + count >= rows.length;
				if (covered.length === count && !continues) return;
				const last = covered.at(-1)!;
				const origin = {
					xPx: geometry.xPx,
					...(geometry.mergeOriginId ? { originId: geometry.mergeOriginId } : {}),
				};
				// Cut between two of its rows, the merge closes with its bottom border on this page,
				// and Word keeps that border's width free below the last line it keeps here.
				let closingBorderPx = 0;
				if (covered.length < count) {
					geometry.mergeRows = covered.length;
					const edge = last.geometry?.[mergedCellIndex(last.geometry, origin)];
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
				if (endingHere && grownFromPx !== undefined && !last.spacing)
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
					...origin,
					boxes: after,
					rowsLeft: count - covered.length + (continues ? 1 : 0),
					topPx: first.yPx - (first.spaceBeforePx ?? 0),
					spaceAfterPx: geometry.mergeEnd?.spaceAfterPx ?? 0,
				});
			});
		});
	// The merges that end in the split row close it; those that go on below are cut where it ends.
	cutMerges(true);
	if (grownBottomPx !== undefined) closeGrownRow(rows.at(-1)!, grownBottomPx, grownFromPx!);
	cutMerges(false);
	return carries;
}

/** Ends a row that grew for a merge below the last line of the merge that the page keeps. */
function closeGrownRow(row: LayoutTableRowBox, bottomPx: number, minimumPx: number): void {
	const own = (row.geometry ?? [])
		.filter((cell) => !cell.mergeContinuation && !cell.mergeRows)
		.map((cell) => cell.contentHeightPx);
	row.heightPx = Math.min(row.heightPx, Math.max(bottomPx - row.yPx, minimumPx, ...own));
	for (const cell of row.geometry ?? [])
		if (cell.alignmentHeightPx !== undefined) cell.alignmentHeightPx = row.heightPx;
}

/**
 * A row below a cut with the merges as they are on its page: the text that the cut carried here
 * goes at the top of its column, and the row grows where a merge that ends in it needs more than
 * the rows give. The height planned before the cut no longer holds: both the carried text and the
 * rows above it start at the top of the page. `reachPx` is how far the merges that began above on
 * this page and end here reach below the row's top, without what closes them.
 */
export function settleMergedRow(
	placed: RowLayout,
	carries: readonly MergeCarry[],
	reachPx: number | undefined,
	exactHeight: boolean,
): RowLayout {
	let layout = exactHeight ? placed : ungrownRow(placed);
	let needPx = reachPx;
	for (const carry of carries) {
		const index = mergedCellIndex(layout.geometry, carry);
		if (index < 0) continue;
		layout = withCarriedText(layout, carry, index);
		// The text of a merge that ends here is the row's own from now on, and splits with it.
		if (carry.rowsLeft <= 1 && !exactHeight) {
			const textPx = mergeTextPx(layout.geometry[index]!, layout) + mergeClosingPx(layout);
			layout = withHeight(layout, Math.max(layout.heightPx, textPx));
		}
	}
	if (needPx === undefined || exactHeight) return layout;
	needPx += mergeClosingPx(layout);
	if (needPx <= layout.heightPx + 1e-6) return layout;
	return {
		...withHeight(layout, needPx),
		minimumHeightPx: needPx,
		mergedMinimum: true,
		own: { minimumHeightPx: layout.minimumHeightPx ?? 0, heightPx: layout.heightPx },
	};
}

/** A row laid out again from its source, which has no text in the cells that continue a merge. */
export function withRestOfMerges(
	layout: RowLayout,
	rest: RowLayout,
	source: LayoutTableRow,
): RowLayout {
	const carries = rest.cells.flatMap((boxes, index): MergeCarry[] => {
		if (!boxes.length || source.cells[index]?.verticalMerge !== 'continue') return [];
		const topPx = rest.cellPadding?.[index]?.top ?? 0;
		const { xPx, mergeOriginId } = layout.geometry[index]!;
		return [
			{
				xPx,
				...(mergeOriginId ? { originId: mergeOriginId } : {}),
				boxes: boxes.map((box) => ({ ...box, yPx: box.yPx - topPx })),
				rowsLeft: 1,
				topPx,
				spaceAfterPx: rest.trailingPx?.[index] ?? 0,
			},
		];
	});
	return carries.length ? settleMergedRow(layout, carries, undefined, false) : layout;
}

function withHeight(layout: RowLayout, heightPx: number): RowLayout {
	if (heightPx === layout.heightPx) return layout;
	const grownPx = heightPx - layout.heightPx;
	const geometry = layout.geometry.map((cell) =>
		cell.alignmentHeightPx === undefined
			? cell
			: { ...cell, alignmentHeightPx: cell.alignmentHeightPx + grownPx },
	);
	return { ...layout, heightPx, geometry };
}

/** A row at the height of its own cells, without what it grew for the text of a merge. */
function ungrownRow(layout: RowLayout): RowLayout {
	if (!layout.mergedMinimum || !layout.own) return layout;
	const { minimumHeightPx: _grown, mergedMinimum: _merged, own, ...row } = layout;
	return {
		...withHeight(row, own.heightPx),
		...(own.minimumHeightPx ? { minimumHeightPx: own.minimumHeightPx } : {}),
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
		trailingPx: layout.cells.map((_, at) =>
			at === index ? carry.spaceAfterPx : (layout.trailingPx?.[at] ?? 0),
		),
	};
}
