import { cellContentBottom } from './table-content';
import { clipTableFrames } from './table-frames';
import type { LayoutParagraphBox } from './result';
import { fitTurnedBox } from './rotated-table-cell-layout';
import type { RowLayout } from './table-layout';
import { expectDefined } from '../expect-defined';
import { PAGE_BOTTOM_TOLERANCE_PX } from './units';

interface CellSplit {
	before: LayoutParagraphBox[];
	after: LayoutParagraphBox[];
	beforeHeightPx: number;
	afterOrigin?: number;
	afterTrailingPx: number;
	/** The cell's final space after, when its whole story stays before the cut. */
	beforeTrailingPx: number;
}

/** Splits one cell's already-laid-out paragraph boxes at `cutHeightPx`, never mid-line. */
export function splitCellAtHeight(
	boxes: LayoutParagraphBox[],
	cutHeightPx: number,
	trailingPx: number,
	paragraphCuts?: ReadonlyMap<string, number>,
): CellSplit {
	const before: LayoutParagraphBox[] = [];
	const after: LayoutParagraphBox[] = [];
	let beforeHeightPx = 0;
	let afterTrailingPx = 0;
	for (const box of boxes) {
		// The same twip boundary can round differently through page geometry and cell padding.
		const cut = (paragraphCuts?.get(box.blockId) ?? cutHeightPx) + PAGE_BOTTOM_TOLERANCE_PX;
		const trailing = box === boxes.at(-1) ? trailingPx : 0;
		const frameBottom = box.tableFragmentBottomPx ?? box.tableFrameInsets?.bottom ?? 0;
		const contentBottom = box.yPx + box.heightPx + frameBottom;
		const finalLine = box.lines.at(-1);
		// Word keeps a cell paragraph's space after with its final line when choosing a cut.
		const afterSpacing = finalLine?.spaceAfterPx ?? 0;
		if (contentBottom + afterSpacing <= cut) {
			before.push(box);
			beforeHeightPx = Math.max(beforeHeightPx, contentBottom);
			continue;
		}
		const beforeLines = box.lines.filter(
			(line) =>
				box.yPx +
					line.yPx +
					line.heightPx +
					(line === finalLine ? afterSpacing : 0) +
					frameBottom <=
				cut,
		);
		const afterLines = box.lines.slice(beforeLines.length);
		if (beforeLines.length) {
			const bottom = beforeLines.at(-1)!.yPx + beforeLines.at(-1)!.heightPx;
			before.push({ ...box, heightPx: bottom, lines: beforeLines });
			beforeHeightPx = Math.max(beforeHeightPx, box.yPx + bottom + frameBottom);
		}
		if (afterLines.length) {
			afterTrailingPx += trailing;
			const { spaceBeforePx, ...content } = box;
			const shift = expectDefined(afterLines[0], 'first line after split').yPx;
			after.push({
				...content,
				...(!beforeLines.length && spaceBeforePx ? { spaceBeforePx } : {}),
				yPx: box.yPx + shift,
				heightPx: afterLines.at(-1)!.yPx + afterLines.at(-1)!.heightPx - shift,
				lines: afterLines.map((line) => ({ ...line, yPx: line.yPx - shift })),
				...(box.frame?.topPx ? { frame: { ...box.frame, topPx: 0 } } : {}),
			});
		}
	}
	// Nested cells have paragraphs running in parallel, rather than a single sequential story.
	const afterOrigin = Math.min(
		...after.map((box) => box.yPx - (box.tableFrameInsets?.top ?? 0) - (box.spaceBeforePx ?? 0)),
	);
	for (const box of after) box.yPx -= afterOrigin;
	return {
		before,
		after,
		beforeHeightPx,
		afterTrailingPx,
		beforeTrailingPx: after.length || !before.length ? 0 : trailingPx,
		...(after.length ? { afterOrigin } : {}),
	};
}

export interface RowSplit {
	before: RowLayout;
	after: RowLayout | null;
}

/** Whether a cell starts a merge of paragraphs over more rows than this one. */
export const runsThroughRows = (row: RowLayout, index: number): boolean =>
	(row.geometry[index]?.mergeRows ?? 1) > 1 &&
	row.cells[index]!.length > 0 &&
	!row.cellTables?.[index]?.length;

/**
 * Splits a row that does not fit in `cutHeightPx` of remaining page/column
 * space, including bottom padding. Cells normally share the same cut; optional
 * individual cuts defer a marker without truncating neighboring unreferenced cells.
 * Paragraph-specific cuts are used for independently continued inner stories; their tail
 * must be source-reflowed by the table flow before placement to restore independent origins.
 * Splits never cut a line, and continuation fragments retain their top and bottom padding.
 * Returns `after: null` when every cell fit (nothing left to continue).
 */
export function splitRowAtHeight(
	row: RowLayout,
	cutHeightPx: number,
	cellCuts?: readonly number[],
	paragraphCuts?: ReadonlyMap<string, number>,
): RowSplit {
	const splits = row.cells.map((cell, index) => {
		const padding = row.cellPadding?.[index] ?? { top: 0, bottom: 0 };
		const cuts = paragraphCuts
			? new Map(
					cell.flatMap((box) => {
						const cut = paragraphCuts.get(box.blockId);
						return cut === undefined ? [] : [[box.blockId, cut - padding.bottom] as const];
					}),
				)
			: undefined;
		// The text of a merge runs on through its rows, and is cut at the last one on the page.
		if (runsThroughRows(row, index))
			return {
				before: cell,
				after: [],
				beforeHeightPx: 0,
				afterTrailingPx: 0,
				beforeTrailingPx: 0,
			};
		const split = splitCellAtHeight(
			cell,
			(cellCuts?.[index] ?? cutHeightPx) - padding.bottom,
			row.trailingPx?.[index] ?? 0,
			cuts,
		);
		if (split.before.length) split.beforeHeightPx += padding.bottom;
		if (split.after.length)
			split.after = split.after.map((box) => ({ ...box, yPx: box.yPx + padding.top }));
		return split;
	});
	const anyAfter = splits.some((split) => split.after.length > 0);
	const beforeHeightPx = Math.max(
		Math.min(cutHeightPx, row.minimumHeightPx ?? 0),
		...splits.map((split) => split.beforeHeightPx),
	);
	const before: RowLayout = {
		heightPx: beforeHeightPx,
		cells: splits.map((split, index) =>
			split.before.map((box) =>
				fitTurnedBox(box, split.beforeHeightPx - (row.cellPadding?.[index]?.bottom ?? 0)),
			),
		),
		...(row.rotatedCells ? { rotatedCells: row.rotatedCells } : {}),
		...(row.cellTables
			? {
					cellTables: row.cellTables.map((tables, index) =>
						clipTableFrames(
							tables,
							0,
							splits[index]!.beforeHeightPx - (row.cellPadding?.[index]?.bottom ?? 0),
						),
					),
				}
			: {}),
		geometry: row.geometry.map(({ mergeRows, ...geometry }, index) =>
			mergeRows && runsThroughRows(row, index)
				? { ...geometry, mergeRows }
				: {
						...geometry,
						// Word aligns a cell that ends before the cut with its last paragraph's space after.
						contentHeightPx: splits[index]!.beforeHeightPx + splits[index]!.beforeTrailingPx,
						...(row.borderBottomPx !== undefined ? { alignmentHeightPx: beforeHeightPx } : {}),
					},
		),
		...(row.cellPadding ? { cellPadding: row.cellPadding } : {}),
		...(row.borderBottomPx !== undefined ? { borderBottomPx: row.borderBottomPx } : {}),
		...(row.marginBottomPx ? { marginBottomPx: row.marginBottomPx } : {}),
		...(row.spacing ? { spacing: row.spacing } : {}),
	};
	// The rest of a merge's text continues below a row that grew to hold it (p08).
	const mergeContinues = row.mergedMinimum && (row.minimumHeightPx ?? 0) > beforeHeightPx + 1e-6;
	if (!anyAfter && !mergeContinues) return { before, after: null };
	// The tail of a cell story ends with the space after its last paragraph.
	// The rest of a row has its whole minimum height again, but what the row grew for a merge is
	// measured anew on the next page (`settleMergedRow`).
	const minimumHeightPx = (row.mergedMinimum ? row.own?.minimumHeightPx : row.minimumHeightPx) ?? 0;
	const afterHeightPx = Math.max(
		minimumHeightPx,
		...splits.map(
			(split, index) =>
				cellContentBottom(split.after, row.cellPadding?.[index]?.bottom ?? 0) +
				split.afterTrailingPx,
		),
	);
	const after: RowLayout = {
		heightPx: afterHeightPx,
		...(minimumHeightPx ? { minimumHeightPx } : {}),
		cells: splits.map((split) => split.after),
		...(row.cellTables
			? {
					cellTables: row.cellTables.map((tables, index) =>
						splits[index]!.after.length
							? clipTableFrames(
									tables,
									splits[index]!.afterOrigin ?? 0,
									row.heightPx,
									row.cellPadding?.[index]?.top ?? 0,
								)
							: [],
					),
				}
			: {}),
		// Word 16 sets the rest of a split row at the top of its cells, whatever their alignment.
		geometry: row.geometry.map(
			({ mergeRows: _merge, verticalAlign: _align, ...geometry }, index) => ({
				...geometry,
				contentHeightPx:
					cellContentBottom(splits[index]!.after, row.cellPadding?.[index]?.bottom ?? 0) +
					splits[index]!.afterTrailingPx,
				...(row.borderBottomPx !== undefined ? { alignmentHeightPx: afterHeightPx } : {}),
			}),
		),
		...(row.cellPadding ? { cellPadding: row.cellPadding } : {}),
		...(row.trailingPx ? { trailingPx: splits.map((split) => split.afterTrailingPx) } : {}),
		...(row.borderBottomPx !== undefined ? { borderBottomPx: row.borderBottomPx } : {}),
		...(row.marginBottomPx ? { marginBottomPx: row.marginBottomPx } : {}),
		...(row.spacing ? { spacing: row.spacing } : {}),
	};
	return { before, after };
}
