// Floating tables (`w:tblpPr`, ECMA-376 17.4.58): placed out of the text flow at their frame
// position, like floating pictures, without taking room from the flow; the text of their page
// wraps around them on the next layout pass (wrap.ts).
import { floatPosition } from './floats';
import { layoutBorderedRow, TableFragmentBorders } from './table-border-layout';
import { nestedFrameProfile, tableFrameWidth } from './nested-frame-profile';
import { cellParagraphs } from './table-cell-layout';
import type { PageCursor } from './page-cursor';
import type { TextMeasurer } from './measure';
import type { LayoutTable, LayoutTableFloating } from './input';
import type { LayoutTableBox, LayoutTableRowBox } from './result';

export const FLOATING_TABLE_NOTE =
	'Floating tables are placed whole on the page where they occur and text wraps around their rectangle; narrow gaps beside them stay empty.';
export const FLOATING_TABLE_IN_FLOW_NOTE =
	'Floating tables that do not fit on their page, hold footnote references or merge cells vertically are laid out in the text flow.';

const paragraphAlignmentTwips = { top: -4, center: -8, bottom: -12, inside: -16, outside: -20 };

export function floatingTableWrap(
	frame: LayoutTableFloating,
): NonNullable<LayoutTableBox['floating']> {
	return {
		...frame.distance,
		...(frame.alignH ? {} : { positionedByOffset: true }),
		...(frame.alignH === 'center' ? { centeringAnchor: frame.relativeFromH } : {}),
	};
}

export function floatingTablePosition(
	cursor: PageCursor,
	frame: LayoutTableFloating,
	widthPx: number,
	heightPx: number,
): { xPx: number; yPx: number } {
	const { alignV, outerCellMarginsPx, alignmentExtraWidthPx = 0, ...anchor } = frame;
	const { left, right } = outerCellMarginsPx ?? { left: 0, right: 0 };
	// With a text anchor, Word uses small offsets from the current text position for these values.
	const vertical =
		alignV && frame.relativeFromV === 'paragraph'
			? { offsetYPx: paragraphAlignmentTwips[alignV] / 15 }
			: alignV
				? { alignV }
				: {};
	const { xPx, yPx } = floatPosition(
		{
			...anchor,
			...vertical,
			widthPx: Math.max(0, widthPx - left - right) + alignmentExtraWidthPx,
			heightPx,
		},
		cursor.page,
		cursor.column,
		{ topPx: cursor.page.marginTopPx + cursor.y, heightPx },
	);
	return { xPx: xPx - left, yPx };
}

/** Floating placement keeps to tables it lays out whole: no notes and no vertical merges. */
function floatable(table: LayoutTable): boolean {
	return table.rows.every((row) =>
		row.cells.every(
			(cell) =>
				!cell.verticalMerge &&
				!(cell.rowSpan && cell.rowSpan > 1) &&
				cellParagraphs(cell).every((paragraph) => !paragraph.footnotes?.length),
		),
	);
}

function overlapsEarlierTable(
	cursor: PageCursor,
	x: number,
	y: number,
	widthPx: number,
	heightPx: number,
): boolean {
	const { marginLeftPx, marginTopPx, columns } = cursor.page;
	return columns.some((column) =>
		column.blocks.some((block) => {
			if (block.kind !== 'table' || !block.floating) return false;
			const left = marginLeftPx + column.xPx + (block.xPx ?? 0);
			const top = marginTopPx + block.yPx;
			return (
				left < x + widthPx &&
				left + (block.widthPx ?? column.widthPx) > x &&
				top < y + heightPx &&
				top + block.heightPx > y
			);
		}),
	);
}

/**
 * Places a floating table on the current page at its frame position, without advancing the flow.
 * Returns false, placing nothing, for a table that must be laid out in the flow instead.
 */
export function placeFloatingTable(
	cursor: PageCursor,
	table: LayoutTable & { floating: NonNullable<LayoutTable['floating']> },
	measurer: TextMeasurer,
	note: (message: string) => void,
	pinnedY?: Map<string, { pageIndex: number; yPx: number }>,
): boolean {
	if (!floatable(table)) {
		note(FLOATING_TABLE_IN_FLOW_NOTE);
		return false;
	}
	const widthPx = table.widthPx ?? cursor.columnWidthPx;
	// Rows reserve their borders as a body table's do: shared edges once, the last bottom edge kept.
	const profile = nestedFrameProfile(table, widthPx, true);
	const borders = new TableFragmentBorders();
	const rows: LayoutTableRowBox[] = [];
	let heightPx = 0;
	for (const row of table.rows) {
		const layout = layoutBorderedRow(
			row,
			widthPx,
			measurer,
			note,
			profile,
			undefined,
			undefined,
			cursor.page,
		);
		heightPx += borders.remove(rows.at(-1));
		rows.push({
			yPx: heightPx,
			heightPx: layout.heightPx,
			repeated: false,
			cells: layout.cells,
			geometry: layout.geometry,
			...(layout.cellTables ? { cellTables: layout.cellTables } : {}),
		});
		heightPx += layout.heightPx;
		borders.record(layout.borderBottomPx);
	}
	heightPx += borders.restore(rows.at(-1));
	if (!profile) {
		// Without a measured border profile the rows hold no border room; the frame still includes
		// the outer top and bottom edges, which text must clear.
		const edge = (row: LayoutTable['rows'][number] | undefined, side: 'top' | 'bottom') =>
			Math.max(0, ...(row?.cells ?? []).map((cell) => cell.borders?.[side]?.widthPx ?? 0));
		heightPx += edge(table.rows[0], 'top') + edge(table.rows.at(-1), 'bottom');
	}
	const frame = table.floating;
	const paintedWidth = tableFrameWidth(widthPx, profile);
	const computePosition = () => floatingTablePosition(cursor, frame, paintedWidth, heightPx);
	let position = computePosition();
	// A negative-offset table stays pinned when its own wrap moves the preceding line (#593).
	// An earlier table can also move that line. In that case an overlapping pin is stale.
	const isNegativeParagraphAnchor =
		frame.relativeFromV === 'paragraph' && (frame.offsetYPx ?? 0) < 0;
	const pinned = isNegativeParagraphAnchor ? pinnedY?.get(table.id) : undefined;
	let topPx = position.yPx;
	const reusePin =
		pinned?.pageIndex === cursor.page.index &&
		(pinned.yPx >= topPx ||
			!overlapsEarlierTable(cursor, position.xPx, pinned.yPx, paintedWidth, heightPx));
	if (reusePin) topPx = pinned.yPx;
	let movedForFit = false;
	// With negative w:tblpY, a floating table that does not fit in the remaining space moves
	// whole to the next page instead of splitting on the current page (#596).
	if (
		(frame.offsetYPx ?? 0) < 0 &&
		topPx + heightPx > cursor.page.heightPx - cursor.page.marginBottomPx + 1e-6 &&
		!cursor.atColumnTop
	) {
		cursor.newPage();
		position = computePosition();
		topPx = Math.max(0, position.yPx);
		movedForFit = true;
	}
	const page = cursor.page;
	const column = cursor.column;
	if (topPx < 0 || topPx + heightPx > page.heightPx - page.marginBottomPx) {
		// Paginated rows start at the same offset and can use the space above the margin on this page.
		if (movedForFit && isNegativeParagraphAnchor) cursor.beginAboveMargin(topPx - page.marginTopPx);
		note(FLOATING_TABLE_IN_FLOW_NOTE);
		return false;
	}
	if (
		isNegativeParagraphAnchor &&
		(!reusePin || pinned.pageIndex !== page.index) &&
		!overlapsEarlierTable(cursor, position.xPx, topPx, paintedWidth, heightPx)
	) {
		pinnedY?.set(table.id, { pageIndex: page.index, yPx: topPx });
	}
	note(FLOATING_TABLE_NOTE);
	const box: LayoutTableBox = {
		kind: 'table',
		blockId: table.id,
		xPx: position.xPx - page.marginLeftPx - column.xPx,
		widthPx: paintedWidth,
		yPx: 0,
		heightPx,
		rows,
		floating: floatingTableWrap(frame),
	};
	cursor.place(box, 0, topPx - page.marginTopPx - cursor.y);
	return true;
}
