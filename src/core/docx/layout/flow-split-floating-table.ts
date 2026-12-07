import { floatingTablePosition } from './flow-floating-table';
import { nestedFrameProfile, tableFrameWidth } from './nested-frame-profile';
import type { LayoutTable, LayoutTableFloating } from './input';
import { PageCursor } from './page-cursor';
import { cellParagraphs } from './table-cell-layout';
import type { Exclusion } from './wrap';

/** Flows the rows at their own width before placing the fragments outside the body flow. */
export function placeSplitFloatingTable(
	cursor: PageCursor,
	table: LayoutTable & { floating: LayoutTableFloating },
	layoutRows: (trial: PageCursor, inFlow: LayoutTable) => void,
	exclusionsAt?: (pageIndex: number) => readonly Exclusion[] | undefined,
): boolean {
	const frame = table.floating;
	const page = cursor.page;
	if (
		frame.allowOverlap !== false ||
		frame.relativeFromV !== 'paragraph' ||
		frame.offsetYPx < 0 ||
		cursor.hasPrecedingBand ||
		page.columns.length !== 1 ||
		page.footnotes?.length ||
		!table.rows.length ||
		table.rows.some((row) =>
			row.cells.some(
				(cell) =>
					cell.blocks?.some((block) => block.kind === 'table') ||
					cellParagraphs(cell).some((paragraph) => paragraph.footnotes?.length),
			),
		)
	)
		return false;

	const width = table.widthPx ?? cursor.columnWidthPx;
	const paintedWidth = tableFrameWidth(width, nestedFrameProfile(table, width, true));
	const { xPx, yPx } = floatingTablePosition(cursor, frame, paintedWidth, 0);
	// A wrapping picture can shorten the track available to a floating table on its continuations.
	if (
		exclusionsAt?.(page.index)?.some(
			(exclusion) =>
				!exclusion.fromTable &&
				exclusion.yPx < page.heightPx - page.marginBottomPx &&
				exclusion.yPx + exclusion.heightPx > page.marginTopPx &&
				(exclusion.topAndBottom ||
					(exclusion.xPx < xPx + paintedWidth && exclusion.xPx + exclusion.widthPx > xPx)),
		)
	)
		return false;
	let top = yPx - page.marginTopPx;
	let hasEarlierFloat = false;
	for (const column of page.columns) {
		const columnLeft = page.marginLeftPx + column.xPx;
		for (const block of column.blocks) {
			if (block.kind !== 'table' || !block.floating) continue;
			hasEarlierFloat = true;
			const left = columnLeft + (block.xPx ?? 0);
			if (left < xPx + paintedWidth && left + (block.widthPx ?? column.widthPx) > xPx)
				top = Math.max(top, block.yPx + block.heightPx);
		}
	}
	const trial = new PageCursor([], page, {
		count: 1,
		gapPx: 0,
		widths: [{ widthPx: width, gapPx: 0 }],
	});
	trial.advanceTo(Math.max(0, top));
	const { floating: _floating, autofit: _autofit, ...inFlow } = table;
	layoutRows(trial, inFlow);
	// Word advances a vertically aligned table when it would split beside an earlier table.
	if (frame.alignV && hasEarlierFloat && trial.pages.length > 1) {
		cursor.newPage();
		return placeSplitFloatingTable(cursor, table, layoutRows, exclusionsAt);
	}

	for (const fragment of trial.pages) {
		// The next table begins on this table's last page and can sit next to its continuation.
		if (fragment.index) cursor.newPage();
		// The small alignment offset may cross the preceding line's edge without rewrapping it.
		const wrapInset = fragment.index === 0 && frame.alignV ? Math.max(0, cursor.y - top) : 0;
		for (const box of fragment.columns[0]?.blocks ?? []) {
			if (box.kind !== 'table') continue;
			cursor.place(
				{
					...box,
					xPx: xPx - cursor.page.marginLeftPx - cursor.column.xPx,
					widthPx: box.widthPx ?? paintedWidth,
					floating: {
						...frame.distance,
						topPx: frame.distance.topPx - wrapInset,
						...(frame.alignH ? {} : { positionedByOffset: true }),
						...(frame.spaceAfterAbove && { spaceAfterAbove: true }),
					},
				},
				0,
				box.yPx - cursor.y + (fragment.index === 0 ? Math.min(top, 0) : 0),
			);
		}
	}
	return true;
}
