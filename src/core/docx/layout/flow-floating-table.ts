// Floating tables (`w:tblpPr`, ECMA-376 17.4.58): placed out of the text flow at their frame
// position, like floating pictures, without taking room from the flow; the text of their page
// wraps around them on the next layout pass (wrap.ts).
import { floatPosition } from './floats';
import { drawingSizePage } from './float-relative-size';
import {
	layoutBorderedRow,
	restoreFloatingEdges,
	TableFragmentBorders,
} from './table-border-layout';
import { mirroredFloatShift } from './mirror-table';
import { nestedFrameProfile, tableFrameWidth } from './nested-frame-profile';
import { cellParagraphs } from './table-cell-layout';
import { settleSpacedRows } from './spaced-row-fragments';
import { alignMergedCells, MergedRowPlan } from './table-merged-rows';
import { deferRotatedCellText, layOutRotatedCellText } from './table-rotated-text';
import { placeRotatedTableCells, type RotatedTableCell } from './rotated-table-cell-layout';
import { FLOATING_TABLE_MIN_SIDE_WIDTH_PX } from './wrap';
import type { PageCursor } from './page-cursor';
import type { TextMeasurer } from './measure';
import type { LayoutTable, LayoutTableRow, LayoutTableFloating } from './input';
import type { LayoutPageBox, LayoutTableBox, LayoutTableRowBox } from './result';

export const FLOATING_TABLE_NOTE =
	'Text wraps around the rectangular bounds of floating tables; narrow gaps beside them stay empty.';
export const FLOATING_TABLE_IN_FLOW_NOTE =
	'Floating tables that do not fit on their page or hold footnote references are laid out in the text flow.';

const paragraphAlignmentTwips = { top: -4, center: -8, bottom: -12, inside: -16, outside: -20 };

export function floatingTablePosition(
	cursor: PageCursor,
	frame: LayoutTableFloating,
	widthPx: number,
	heightPx: number,
	anchorYPx = cursor.y,
): { xPx: number; yPx: number } {
	const { left, right } = frame.outerCellMarginsPx ?? { left: 0, right: 0 };
	const { alignV, ...anchor } = frame;
	// With a text anchor, Word uses small offsets from the current text position for these values.
	const vertical =
		alignV && frame.relativeFromV === 'paragraph'
			? { offsetYPx: paragraphAlignmentTwips[alignV] / 15 }
			: alignV
				? { alignV }
				: {};
	const { xPx, yPx } = floatPosition(
		{ ...anchor, ...vertical, widthPx: Math.max(0, widthPx - left - right), heightPx },
		cursor.page,
		cursor.column,
		{ topPx: cursor.page.marginTopPx + anchorYPx, heightPx },
	);
	return { xPx: xPx - left + mirroredFloatShift(frame), yPx };
}

/** Floating placement keeps to tables it lays out whole: no notes and no vertical merges. */
type PaginateFloatingRows = (
	topPx: number,
	bottomPx: number,
) => readonly (LayoutTableBox | undefined)[] | undefined;

/** Whole floating tables with note references still use the page's ordinary note flow. */
function floatable(table: LayoutTable): boolean {
	return table.rows.every((row) =>
		row.cells.every((cell) =>
			cellParagraphs(cell).every((paragraph) => !paragraph.footnotes?.length),
		),
	);
}

function blockingTables(
	page: LayoutPageBox,
	xPx: number,
	widthPx: number,
	allowOverlap: boolean,
): { top: number; bottom: number }[] {
	const blockers: { top: number; bottom: number }[] = [];
	for (const column of page.columns)
		for (const box of column.blocks) {
			if (box.kind !== 'table' || !box.floating || box.widthPx === undefined) continue;
			if (allowOverlap && box.floating.allowOverlap !== false) continue;
			const left = page.marginLeftPx + column.xPx + (box.xPx ?? 0);
			if (left >= xPx + widthPx - 1e-6 || left + box.widthPx <= xPx + 1e-6) continue;
			const top = page.marginTopPx + box.yPx;
			blockers.push({ top, bottom: top + box.heightPx });
		}
	return blockers.sort((a, b) => a.top - b.top);
}

function nonOverlappingTop(
	blockers: readonly { top: number; bottom: number }[],
	topPx: number,
	heightPx: number,
): number {
	for (const { top, bottom } of blockers) {
		if (top < topPx + heightPx - 1e-6 && bottom > topPx + 1e-6) topPx = bottom;
	}
	return topPx;
}

/**
 * Keep a fitting, indivisible line or a wrapped legacy mark before a later full-width table.
 * Rewrapping the earlier
 * line under that table would make it leave the page before the table has been laid out.
 */
function pushesPreviousLineOffPage(
	cursor: PageCursor,
	frame: LayoutTableFloating,
	xPx: number,
	topPx: number,
	widthPx: number,
	heightPx: number,
): boolean {
	if (
		cursor.page.columns.length !== 1 ||
		(frame.relativeFromV !== 'paragraph' && frame.relativeFromV !== 'margin')
	)
		return false;
	const preceding = cursor.column.blocks.at(-1);
	if (preceding?.kind !== 'paragraph' || preceding.lines.length !== 1) return false;
	const [line] = preceding.lines;
	if (!line) return false;
	const previousBlock = cursor.column.blocks.at(-2);
	const legacyWrappedMark =
		frame.spaceAfterAbove &&
		frame.relativeFromV === 'paragraph' &&
		frame.offsetYPx < 0 &&
		line.gapBeforePx &&
		line.fragments.length === 0 &&
		previousBlock?.kind === 'table' &&
		previousBlock.floating?.spaceAfterAbove;
	if (!legacyWrappedMark && (line.gapBeforePx || !line.fragments.some(({ text }) => text)))
		return false;
	const lineTop = cursor.page.marginTopPx + preceding.yPx + line.yPx;
	// A legacy mark already below an earlier float keeps its spacing before the next float.
	const lineExtent = legacyWrappedMark
		? Math.max(line.heightPx, cursor.page.marginTopPx + cursor.y - lineTop)
		: line.heightPx;
	const limit = cursor.page.heightPx - cursor.page.marginBottomPx;
	const exclusionTop = topPx - frame.distance.topPx;
	const exclusionBottom = topPx + heightPx + frame.distance.bottomPx;
	if (
		heightPx > limit - cursor.page.marginTopPx ||
		lineTop >= exclusionTop ||
		lineTop + lineExtent <= exclusionTop ||
		lineTop + lineExtent > limit ||
		exclusionBottom + lineExtent <= limit
	)
		return false;
	const left = cursor.page.marginLeftPx + cursor.column.xPx;
	const right = left + cursor.columnWidthPx;
	return (
		xPx - frame.distance.leftPx - left <= FLOATING_TABLE_MIN_SIDE_WIDTH_PX &&
		right - (xPx + widthPx + frame.distance.rightPx) <= FLOATING_TABLE_MIN_SIDE_WIDTH_PX
	);
}

/** Fragment boundaries cannot cut a vertical merge (keepNext does not link floating rows). */
function breakableRows(rows: readonly LayoutTableRow[]): number[] {
	const boundaries = [0];
	let through = 0;
	for (const [index, row] of rows.entries()) {
		through = Math.max(through, index + Math.max(1, ...row.cells.map((cell) => cell.rowSpan ?? 1)));
		if (index + 1 >= through || index + 1 === rows.length) boundaries.push(index + 1);
	}
	return boundaries;
}

/**
 * Where a negative-offset floating table anchored to text was pinned (#593): its page, its top
 * and its text anchor's top on that same page when the pin was taken.
 */
export interface FloatingTablePin {
	pageIndex: number;
	yPx: number;
	anchorPx?: number;
}

/**
 * Places a floating table at its frame position, without advancing the body position on that page.
 * Returns false, placing nothing, for a table that must be laid out in the flow instead.
 */
export function placeFloatingTable(
	cursor: PageCursor,
	table: LayoutTable & { floating: NonNullable<LayoutTable['floating']> },
	measurer: TextMeasurer,
	note: (message: string) => void,
	pinnedY?: Map<string, FloatingTablePin>,
	paginateRows?: PaginateFloatingRows,
): boolean {
	if (!floatable(table)) {
		note(FLOATING_TABLE_IN_FLOW_NOTE);
		return false;
	}
	const widthPx = table.widthPx ?? cursor.columnWidthPx;
	const sizePage = drawingSizePage(cursor.page, cursor.page.index + 1);
	// Rows reserve their borders as a body table's do: shared edges once, the last bottom edge kept.
	const profile = nestedFrameProfile(table, widthPx, true);
	const borders = new TableFragmentBorders();
	const rows: LayoutTableRowBox[] = [];
	const bottomBorders: number[] = [];
	const merged = new MergedRowPlan(table.rows);
	const sources = new WeakMap<LayoutTableRowBox, LayoutTableRow>();
	const rotatedCells = new WeakMap<LayoutTableRowBox, ReadonlyMap<number, RotatedTableCell>>();
	let heightPx = 0;
	for (const [index, source] of table.rows.entries()) {
		merged.plan(index, (row, owner) =>
			layoutBorderedRow(
				deferRotatedCellText(row, owner),
				widthPx,
				measurer,
				() => {},
				profile,
				undefined,
				undefined,
				sizePage,
			),
		);
		const row = deferRotatedCellText(merged.effective(source), source);
		const layout = layoutBorderedRow(
			row,
			widthPx,
			measurer,
			note,
			profile,
			undefined,
			undefined,
			sizePage,
		);
		heightPx += borders.remove(rows.at(-1));
		const rowBox: LayoutTableRowBox = {
			yPx: heightPx,
			heightPx: layout.heightPx,
			repeated: false,
			cells: layout.cells,
			geometry: layout.geometry,
			...(layout.cellTables ? { cellTables: layout.cellTables } : {}),
			...(layout.spacing ? { spacing: layout.spacing } : {}),
		};
		rows.push(rowBox);
		bottomBorders.push(layout.borderBottomPx ?? 0);
		if (layout.rotatedCells) rotatedCells.set(rowBox, layout.rotatedCells);
		if (source.cells.some((cell) => cell.textRotation)) sources.set(rowBox, source);
		heightPx += layout.heightPx;
		borders.record(layout.borderBottomPx);
	}
	heightPx += borders.restore(rows.at(-1));
	const edge = (row: LayoutTableRow | undefined, side: 'top' | 'bottom') =>
		Math.max(0, ...(row?.cells ?? []).map((cell) => cell.borders?.[side]?.widthPx ?? 0));
	if (!profile) {
		// Without a measured border profile the rows hold no border room; the frame still includes
		// the outer top and bottom edges, which text must clear.
		heightPx += edge(table.rows[0], 'top') + edge(table.rows.at(-1), 'bottom');
	}
	const frame = table.floating;
	// The grid ends at the middle of the two outside rails. Align the outside of the frame.
	const frameWidthPx = tableFrameWidth(widthPx, profile);
	const computePosition = (yPx = cursor.y) => {
		const position = floatingTablePosition(cursor, frame, frameWidthPx, heightPx, yPx);
		const indent = frame.paragraphFrameIndentPx;
		if (indent !== undefined) {
			const columnLeft = cursor.page.marginLeftPx + cursor.column.xPx;
			const left = frame.autoParagraphFrameX
				? columnLeft - frameWidthPx - frame.distance.rightPx + indent
				: position.xPx;
			position.xPx = Math.max(indent, left);
		}
		return position;
	};
	let position = computePosition();
	// A negative-offset table stays pinned when its own wrap moves the preceding line (#593).
	// An earlier table can also move that line. In that case an overlapping pin is stale.
	const isNegativeParagraphAnchor =
		frame.relativeFromV === 'paragraph' && (frame.offsetYPx ?? 0) < 0;
	const pinned = isNegativeParagraphAnchor ? pinnedY?.get(table.id) : undefined;
	const pinnedTop = pinned?.pageIndex === cursor.page.index ? pinned.yPx : undefined;
	// Keep the pin when this table wraps its own anchor. If an earlier table moved the text
	// anchor below its frame, this table follows that moved anchor instead. An anchor that was
	// already below that table when the pin was taken was not moved by it: the frame overlapping
	// the earlier table's bottom is where Word puts it (2486: the frame starts 1 pt inside the
	// previous floating table and stays on its page).
	const anchorTop = cursor.page.marginTopPx + cursor.y;
	const pinnedAnchor = pinned?.anchorPx;
	const wrappedBelowEarlierTable =
		pinnedTop !== undefined &&
		blockingTables(cursor.page, position.xPx, widthPx, false).some(
			({ top, bottom }) =>
				pinnedTop < bottom - 1e-6 &&
				pinnedTop + heightPx > top + 1e-6 &&
				anchorTop >= bottom - 1e-6 &&
				!(pinnedAnchor !== undefined && pinnedAnchor >= bottom - 1e-6),
		);
	let topPx = wrappedBelowEarlierTable ? position.yPx : (pinnedTop ?? position.yPx);
	let movedForFit = false;
	// With negative w:tblpY, a floating table that does not fit in the remaining space moves
	// whole to the next page instead of splitting on the current page (#596).
	if (
		!cursor.atColumnTop &&
		(((frame.offsetYPx ?? 0) < 0 &&
			topPx + heightPx > cursor.page.heightPx - cursor.page.marginBottomPx + 1e-6) ||
			pushesPreviousLineOffPage(cursor, frame, position.xPx, topPx, widthPx, heightPx))
	) {
		cursor.newPage();
		position = computePosition();
		topPx = Math.max(0, position.yPx);
		movedForFit = true;
	}
	const allowsOverlap = frame.allowOverlap !== false;
	const adjustedTop = () =>
		nonOverlappingTop(
			blockingTables(cursor.page, position.xPx, widthPx, allowsOverlap),
			topPx,
			heightPx,
		);
	const bottomLimit = () =>
		Math.min(
			cursor.page.heightPx - cursor.page.marginBottomPx,
			cursor.page.marginTopPx + cursor.y + cursor.remainingHeightPx(),
		);
	const fits = (top: number) => top >= 0 && top + heightPx <= bottomLimit() + 1e-6;
	const adjusted = adjustedTop();
	if (adjusted > topPx && !fits(adjusted) && fits(computePosition(0).yPx)) {
		cursor.newPage();
		position = computePosition();
		topPx = position.yPx;
	} else topPx = adjusted;
	if (table.cellSpacing) settleSpacedRows(rows);
	alignMergedCells(rows);
	placeRotatedTableCells(rows, rotatedCells, measurer, note);
	layOutRotatedCellText(rows, sources, measurer, note);
	const place = (
		x: number,
		top: number,
		fragmentHeight: number,
		fragment: LayoutTableRowBox[],
		paintWidth = widthPx,
	) => {
		const box: LayoutTableBox = {
			kind: 'table',
			blockId: table.id,
			xPx: x - cursor.page.marginLeftPx - cursor.column.xPx,
			widthPx: paintWidth,
			yPx: 0,
			heightPx: fragmentHeight,
			rows: fragment,
			...(table.mirrored && { mirrored: true as const }),
			floating: {
				...frame.distance,
				...(allowsOverlap ? {} : { allowOverlap: false }),
				...(frame.alignH ? { alignH: frame.alignH } : { positionedByOffset: true }),
				...(frame.paragraphFrameIndentPx !== undefined && {
					paragraphFrameIndentPx: frame.paragraphFrameIndentPx,
				}),
				...(frame.autoParagraphFrameX && { autoParagraphFrameX: true }),
				...(frame.spaceAfterAbove && { spaceAfterAbove: true }),
			},
		};
		cursor.place(box, 0, top - cursor.page.marginTopPx - cursor.y);
	};
	if (fits(topPx)) {
		if (
			isNegativeParagraphAnchor &&
			(pinned?.pageIndex !== cursor.page.index || wrappedBelowEarlierTable)
		) {
			// A pin may overlap the tables this one is allowed to overlap, as its placement does.
			const blockers = blockingTables(cursor.page, position.xPx, widthPx, allowsOverlap);
			if (nonOverlappingTop(blockers, topPx, heightPx) === topPx)
				pinnedY?.set(table.id, {
					pageIndex: cursor.page.index,
					yPx: topPx,
					// The anchor on the pin's own page: the fit checks above can have moved the table,
					// and its anchor, to the next page since `anchorTop` was taken.
					anchorPx: cursor.page.marginTopPx + cursor.y,
				});
		}
		note(FLOATING_TABLE_NOTE);
		place(position.xPx, topPx, heightPx, rows);
		return true;
	}
	// Word 2010 documents (compatibility mode 14) with `w:doNotBreakWrappedTables` keep the table
	// whole: it moves up to end at the paper's bottom edge, and one taller than the paper takes its
	// anchor to the next page, starts at the paper's top edge and is cut off below (measured,
	// `table-word-layout` p27, p28).
	if (frame.keepWhole) {
		if (heightPx > cursor.page.heightPx + 1e-6 && !cursor.atColumnTop) {
			cursor.newPage();
			position = computePosition();
			topPx = position.yPx;
		}
		note(FLOATING_TABLE_NOTE);
		place(
			position.xPx,
			Math.max(0, Math.min(topPx, cursor.page.heightPx - heightPx)),
			heightPx,
			rows,
		);
		return true;
	}
	// Nonnegative offsets anchored to body text share the horizontal frame on continuation pages.
	const intactRows = table.rows.every((row, index) => {
		if (row.cantSplit || row.heightRule === 'exact') return true;
		const laidOut = rows[index]!;
		return (
			!laidOut.cellTables?.some((cell) => cell.length) &&
			laidOut.cells.every((cell) => cell.reduce((lines, p) => lines + p.lines.length, 0) <= 1)
		);
	});
	const hasMerge = table.rows.some((row) => row.cells.some((cell) => (cell.rowSpan ?? 1) > 1));
	if (
		frame.relativeFromV !== 'paragraph' ||
		frame.alignV ||
		frame.offsetYPx < 0 ||
		cursor.page.columns.length !== 1 ||
		table.rows.some((row) => row.isHeader)
	) {
		if (movedForFit && isNegativeParagraphAnchor)
			cursor.beginAboveMargin(topPx - cursor.page.marginTopPx);
		note(FLOATING_TABLE_IN_FLOW_NOTE);
		return false;
	}
	// The table's own borders end and start each fragment of a table with cell spacing.
	if ((!intactRows && !hasMerge) || table.cellSpacing) {
		const start = position.xPx - cursor.page.marginLeftPx - cursor.column.xPx;
		const left = start - frame.distance.leftPx;
		const right = cursor.columnWidthPx - start - widthPx - frame.distance.rightPx;
		// Full-width tables use the ordinary flow until their positioned fragments can
		// share space across intervening body pages.
		const fragments =
			Math.max(left, right) > FLOATING_TABLE_MIN_SIDE_WIDTH_PX + 1e-6
				? paginateRows?.(topPx, bottomLimit())
				: undefined;
		if (!fragments?.length) {
			note(FLOATING_TABLE_IN_FLOW_NOTE);
			return false;
		}
		note(FLOATING_TABLE_NOTE);
		for (const [index, fragment] of fragments.entries()) {
			if (index > 0) cursor.newPage();
			if (fragment) {
				const x = index === 0 ? position.xPx : computePosition().xPx;
				const top = cursor.page.marginTopPx + fragment.yPx;
				const bordered = restoreFloatingEdges(
					fragment,
					table,
					index > 0,
					index + 1 < fragments.length,
				);
				const box = top + bordered.heightPx <= bottomLimit() + 1e-6 ? bordered : fragment;
				place(x, top, box.heightPx, box.rows, box.widthPx);
			}
		}
		return true;
	}
	const boundaries = breakableRows(table.rows);
	const rowBottom = (end: number) => {
		const last = rows[end - 1]!;
		return last.yPx + last.heightPx + (end < rows.length ? (bottomBorders[end - 1] ?? 0) : 0);
	};
	const fragmentHeight = (start: number, end: number) =>
		rowBottom(end) -
		rows[start]!.yPx +
		(profile ? 0 : edge(table.rows[start], 'top') + edge(table.rows[end - 1], 'bottom'));
	const pageHeight = cursor.page.heightPx - cursor.page.marginTopPx - cursor.page.marginBottomPx;
	const firstEnd = boundaries[1];
	if (
		firstEnd === undefined ||
		computePosition(0).yPx + fragmentHeight(0, firstEnd) >
			cursor.page.heightPx - cursor.page.marginBottomPx + 1e-6 ||
		boundaries.some(
			(end, index) => index > 0 && fragmentHeight(boundaries[index - 1]!, end) > pageHeight + 1e-6,
		)
	) {
		note(FLOATING_TABLE_IN_FLOW_NOTE);
		return false;
	}

	note(FLOATING_TABLE_NOTE);
	// Keep the cursor on the last physical page of the table so the next floating table can share it.
	for (let group = 0; group + 1 < boundaries.length;) {
		const start = boundaries[group]!;
		const pos = computePosition();
		const desiredTop = start === 0 ? pos.yPx : cursor.page.marginTopPx;
		const blockers = blockingTables(cursor.page, pos.xPx, widthPx, allowsOverlap);
		let next = group + 1;
		const top = nonOverlappingTop(blockers, desiredTop, fragmentHeight(start, boundaries[next]!));
		const limit = Math.min(
			bottomLimit(),
			blockers.find((blocker) => blocker.top >= top)?.top ?? Infinity,
		);
		const fitsRows = (end: number) => top + fragmentHeight(start, end) <= limit + 1e-6;
		if (!fitsRows(boundaries[next]!) && cursor.hasPageContent) {
			cursor.newPage();
			continue;
		}
		while (next + 1 < boundaries.length && fitsRows(boundaries[next + 1]!)) next++;
		const end = boundaries[next]!;
		const fragment = rows
			.slice(start, end)
			.map((row) => ({ ...row, yPx: row.yPx - rows[start]!.yPx }));
		if (end < rows.length) fragment.at(-1)!.heightPx += bottomBorders[end - 1] ?? 0;
		place(pos.xPx, top, fragmentHeight(start, end), fragment);
		group = next;
		if (end < rows.length) cursor.newPage();
	}
	return true;
}
