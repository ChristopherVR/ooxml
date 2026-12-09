import type { LayoutTableRow } from './input';
import { adjustForWidowOrphan, widowControlEnabled } from './keep-rules';
import type { RowLayout } from './table-layout';
import type { LayoutParagraphBox } from './result';
import { cellParagraphs } from './table-cell-layout';

/**
 * The height a row split at `available` (bottom padding included, as `splitRowAtHeight` takes it)
 * is cut at so that Word's widow and orphan control holds in its cells, or `undefined` when the
 * rule changes nothing. Word applies the rule there as in the body, and cuts every cell of the row
 * at the same height: measured with Word 16 on a three-page table, the row whose two-line
 * description no longer fit moved to the next page whole, its one-line cells too, and with
 * `w:widowControl w:val="0"` the same row split after the description's first line.
 */
export function widowControlCut(
	source: LayoutTableRow,
	row: RowLayout,
	available: number,
): number | undefined {
	const cuts = widowControlCuts(source, row, available);
	const set = cuts.filter((cut): cut is number => cut !== undefined);
	return set.length ? Math.min(...set) : undefined;
}

/**
 * Per-cell cuts for widow and orphan control when every cell keeps some of its content on the
 * page: Word then moves only the lines the rule moves, in their own cell, and fills the other
 * cells to the page end (15: « la thèse) » stays at the foot of page 3 in the French column while
 * the English column's next paragraph moves on). `undefined` when the rule changes nothing or
 * would leave a cell with content empty on the page, where the row is cut at one height
 * ({@link widowControlCut}).
 */
export function widowControlCellCuts(
	source: LayoutTableRow,
	row: RowLayout,
	available: number,
): number[] | undefined {
	const cuts = widowControlCuts(source, row, available);
	if (!cuts.some((cut) => cut !== undefined)) return undefined;
	const keepsContent = row.cells.every((cell, index) => {
		const cut = cuts[index];
		if (cut === undefined || !cell.length) return true;
		const first = cell[0]!;
		const line = first.lines[0];
		return first.yPx + (line ? line.yPx + line.heightPx : 0) <= cut;
	});
	return keepsContent ? cuts.map((cut) => cut ?? available) : undefined;
}

function widowControlCuts(
	source: LayoutTableRow,
	row: RowLayout,
	available: number,
): (number | undefined)[] {
	const paragraphs = new Map(
		source.cells.flatMap(cellParagraphs).map((paragraph) => [paragraph.id, paragraph] as const),
	);
	const cuts: (number | undefined)[] = row.cells.map(() => undefined);
	row.cells.forEach((cell, index) => {
		let lowest: number | undefined;
		const padding = row.cellPadding?.[index]?.bottom ?? 0;
		const cut = available - padding;
		for (const box of cell) {
			const paragraph = paragraphs.get(box.blockId);
			if (!paragraph || !widowControlEnabled(paragraph.widowControl)) continue;
			const at = paragraphWidowCut(box, cut);
			if (at !== undefined) lowest = Math.min(lowest ?? Infinity, at + padding);
		}
		cuts[index] = lowest;
	});
	return cuts;
}

/** Cut just before the lines of a single story that widow/orphan control moves forward. */
export function paragraphWidowCut(box: LayoutParagraphBox, cut: number): number | undefined {
	const bottom = box.tableFragmentBottomPx ?? box.tableFrameInsets?.bottom ?? 0;
	const finalLine = box.lines.at(-1);
	const fitting = box.lines.filter(
		(line) =>
			box.yPx +
				line.yPx +
				line.heightPx +
				(line === finalLine ? (line.spaceAfterPx ?? 0) : 0) +
				bottom <=
			cut,
	).length;
	if (fitting === 0 || fitting >= box.lines.length) return undefined;
	// A continuation (the paragraph already started on an earlier page) has no orphan to keep.
	const continued = (box.lines[0]?.firstToken ?? 0) > 0 || !!box.lines[0]?.firstTokenOffset;
	let kept = adjustForWidowOrphan(box.lines.length, fitting, true);
	if (continued && kept === 0 && fitting > 0)
		kept = box.lines.length - fitting === 1 ? Math.max(1, fitting - 1) : fitting;
	if (kept === fitting) return undefined;
	const last = box.lines[kept - 1];
	// Above the first line that has to move: keep the lines before it, or none of the box.
	return (last ? box.yPx + last.yPx + last.heightPx + bottom : box.yPx) + 1e-6;
}
