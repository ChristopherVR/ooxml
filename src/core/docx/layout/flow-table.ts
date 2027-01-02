import { borrowedBottomPx } from './border-reserve';
import { reflowNestedFragments } from './nested-fragment-edges';
import { tableParagraphKeeps } from './table-paragraph-keeps';
import { widowControlCellCuts, widowControlCut } from './table-widow-cuts';
import { widowControlEnabled } from './keep-rules';
import {
	firstRowLine,
	keptRowsHeight,
	rowStartHeight,
	tableKeepNext,
	type TableKeepNext,
} from './table-keep-next';
import { independentNoteStories, measuredNoteReferences } from './table-note-stories';
import { layoutBorderedRow, TableFragmentBorders } from './table-border-layout';
import { mirroredTableX } from './mirror-table';
import { nestedFrameProfile, tableFrameWidth } from './nested-frame-profile';
import { cellParagraphs } from './table-cell-layout';
import { TableFootnotes } from './table-footnotes';
import type { ReferenceFootnotes } from './reference-footnotes';
import { PageCursor } from './page-cursor';
import { alignMergedCells, MergedRowPlan, mergeTextPx } from './table-merged-rows';
import {
	cutMergedText,
	settleMergedRow,
	withRestOfMerges,
	type MergeCarry,
} from './table-merge-carry';
import { deferRotatedCellText, layOutRotatedCellText } from './table-rotated-text';
import { borderedCellLeftInset, splitRowAtHeight, type RowLayout } from './table-layout';
import { firstLineCuts, runsThroughRows } from './table-row-split';
import { resolveTableAutofit } from './table-autofit';
import {
	floatingTablePosition,
	placeFloatingTable,
	type FloatingTablePin,
} from './flow-floating-table';
import { paragraphFramedTableGroups } from './adapt-table-floating';
import { settleSpacedRows } from './spaced-row-fragments';
import { spacedTextInset } from './table-cell-spacing';
import type { TextMeasurer } from './measure';
import type { LayoutTable, LayoutTableRow, OversizedCantSplitRow } from './input';
import type { LayoutTableBox, LayoutTableRowBox } from './result';
import type { Exclusion } from './wrap';
import { placeRotatedTableCells } from './rotated-table-cell-layout';
import { placeSplitFloatingTable } from './flow-split-floating-table';
import { PAGE_BOTTOM_TOLERANCE_PX } from './units';

/** The first row and any rows that must follow it without a page break. */
export function tableKeepStartHeight(
	source: LayoutTable,
	columnWidth: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
): number {
	const table = resolveTableAutofit(source, columnWidth, measurer);
	const [firstRow] = table.rows;
	if (!firstRow) return 0;
	const width = table.widthPx ?? columnWidth;
	const profile = nestedFrameProfile(table, width, true);
	const measureRow = (row: LayoutTableRow) =>
		layoutBorderedRow(row, width, measurer, note, profile);
	const first = measureRow(firstRow);
	const keep = tableKeepNext(firstRow);
	if (!keep?.wholeRow && !(firstRow.cantSplit && keep?.trailsRow)) return first.heightPx;
	const rowKeeps = table.rows.map((row) => tableKeepNext(row));
	return keptRowsHeight({ table, start: 0, first, rowKeeps, measureRow });
}
import { drawingSizePage } from './float-relative-size';

/** The previous pass put this float over an earlier in-flow table that cannot move below it. */
function blocksEarlierTable(
	cursor: PageCursor,
	float: Exclusion | undefined,
	previousTableId: string | undefined,
): boolean {
	if (!float || !previousTableId) return false;
	const page = cursor.page;
	const floatBottom = float.yPx + float.heightPx;
	return page.columns.some((column) =>
		column.blocks.some((block) => {
			if (block.kind !== 'table' || block.floating || block.blockId !== previousTableId)
				return false;
			const top = page.marginTopPx + block.yPx;
			const left = page.marginLeftPx + column.xPx + (block.xPx ?? 0);
			if (
				float.yPx >= top + block.heightPx - 1e-6 ||
				floatBottom <= top + 1e-6 ||
				float.xPx >= left + (block.widthPx ?? column.widthPx) - 1e-6 ||
				float.xPx + float.widthPx <= left + 1e-6
			)
				return false;
			const continued = cursor.pages.some(
				(earlier) =>
					earlier.index < page.index &&
					earlier.columns.some((col) => col.blocks.some((item) => item.blockId === block.blockId)),
			);
			return continued || floatBottom + block.heightPx > page.heightPx - page.marginBottomPx + 1e-6;
		}),
	);
}

/**
 * Places a table row by row, splitting a row across a page/column boundary
 * unless it is `cantSplit`, and repeating `tblHeader` rows at the top of
 * every page/column fragment the table continues onto. Each fragment the
 * table touches becomes its own `LayoutTableBox` sharing the table's
 * `blockId`, since a single result box can only live in one column.
 * Returns whether an oversized keep chain should flow directly after the last row.
 */
export function placeTable(
	cursor: PageCursor,
	source: LayoutTable,
	measurer: TextMeasurer,
	note: (message: string) => void,
	resolveFootnotes?: ReferenceFootnotes,
	oversizedCantSplitRow: OversizedCantSplitRow = 'split',
	keeps?: {
		followingHeight: () => number;
		precedingHeightPx?: number;
		releaseRowLinks?: boolean;
		/** The rows of a floating table, which Word splits whatever `w:keepNext` its paragraphs carry. */
		floatingRows?: true;
		/** The next floating table in the flow, before any other in-flow table. */
		nextFloatingTableId?: string;
		/** For a floating table: the last in-flow table before it in the flow. */
		previousTableId?: string;
	},
	pinnedFloatingTables?: Map<string, FloatingTablePin>,
	exclusions?: (pageIndex: number) => readonly import('./wrap').Exclusion[] | undefined,
): boolean {
	const firstCell = source.rows[0]?.cells[0];
	const firstBlock = firstCell?.blocks?.[0] ?? firstCell?.paragraphs[0];
	if (firstBlock?.kind === 'paragraph' && firstBlock.pageBreakBefore && cursor.hasPageContent)
		cursor.newPage();
	// AutoFit columns are sized for the text column the table starts in.
	const table = resolveTableAutofit(source, cursor.columnWidthPx, measurer);
	const framedGroups = paragraphFramedTableGroups(table);
	if (framedGroups) {
		for (const [index, group] of framedGroups.entries())
			placeTable(
				cursor,
				group,
				measurer,
				note,
				resolveFootnotes,
				oversizedCantSplitRow,
				index === framedGroups.length - 1 ? keeps : undefined,
				pinnedFloatingTables,
				exclusions,
			);
		return false;
	}
	// A floating table belongs to the paragraph after it: one positioned on the page or its margin
	// goes to the page where that paragraph starts (2293: the anchor does not fit under the last
	// line of page 1, so Word puts the table at its w:tblpY on page 2, not over page 1's text).
	if (
		table.floating &&
		table.floating.relativeFromV !== 'paragraph' &&
		!cursor.atColumnTop &&
		keeps &&
		keeps.followingHeight() > cursor.remainingHeightPx() + 1e-6
	)
		cursor.newPage();
	// One positioned on the page over the in-flow table before it that cannot move below it (a
	// table continued from the page before, or one too tall to fit under it) goes to the next page
	// (M-126: over the continued form; R-flottant-page-haut-3 K10: over a 30-row table).
	// Unless it already pushed an earlier table below itself on this page (R-flottant-page-haut-3,
	// K4: Word keeps it over that table and lets only the anchor move on).
	if (
		table.floating &&
		table.floating.relativeFromV !== 'paragraph' &&
		!cursor.atColumnTop &&
		cursor.tablesPushedByFloat.get(table.id) !== cursor.page.index &&
		blocksEarlierTable(
			cursor,
			exclusions?.(cursor.page.index)?.find((ex) => ex.tableId === table.id),
			keeps?.previousTableId,
		)
	)
		cursor.newPage();
	if (
		table.floating &&
		placeFloatingTable(
			cursor,
			{ ...table, floating: table.floating },
			measurer,
			note,
			pinnedFloatingTables,
			(top, bottom) => {
				const { floating: _floating, autofit: _autofit, ...resolved } = table;
				return paginateFloatingRows(cursor, resolved, measurer, top, bottom);
			},
		)
	)
		return false;
	if (
		table.floating &&
		placeSplitFloatingTable(
			cursor,
			{ ...table, floating: table.floating },
			(trial, inFlow) =>
				placeTable(trial, inFlow, measurer, note, undefined, oversizedCantSplitRow),
			exclusions,
		)
	)
		return false;
	// A table positioned on the page that splits is laid out in the flow, but it still starts at its
	// frame's top when that is further down the page than the text (M-115: w:tblpY 3745 twips from
	// the page edge, under four title lines; Word starts it there and continues it on the next page).
	if (
		table.floating &&
		table.floating.relativeFromV !== 'paragraph' &&
		!table.floating.alignV &&
		table.floating.offsetYPx >= 0
	) {
		const { yPx } = floatingTablePosition(
			cursor,
			table.floating,
			table.widthPx ?? cursor.columnWidthPx,
			0,
		);
		const top = yPx - cursor.page.marginTopPx;
		if (top > cursor.y && top < cursor.y + cursor.remainingHeightPx()) cursor.advanceTo(top);
	}
	// Word only repeats the contiguous header group starting at the first row.
	// A tblHeader flag after the first body row is ignored (ECMA-376 17.4.50).
	const firstBodyRow = table.rows.findIndex((row) => !row.isHeader);
	const headerRows = table.rows.slice(0, Math.max(0, firstBodyRow));
	// Continuation rows retain their source cells even when their height constraint is reset.
	const nativeFragments = new Map(table.rows.map((row) => [row, reflowNestedFragments(row)]));
	const paragraphKeeps = tableParagraphKeeps(table);
	const hasParagraphKeeps = table.rows.some((row) =>
		row.cells.some((cell) => cellParagraphs(cell).some((paragraph) => paragraph.keepLines)),
	);
	let keepWarning = false;

	const profile = nestedFrameProfile(table, table.widthPx ?? cursor.columnWidthPx, true);
	const activeBorders =
		profile !== undefined && (profile.leftPx > 0 || profile.rightPx > 0 || profile.bottomPx > 0);
	const firstCellMargin = table.rows[0]?.cells[0]?.padding?.left ?? 0;
	const spacedInset = spacedTextInset(table.rows[0]);
	const legacyBorderOffset = !table.alignFirstCellText
		? 0
		: spacedInset !== undefined
			? spacedInset + (profile?.leftPx ?? 0) / 2
			: activeBorders
				? borderedCellLeftInset(firstCellMargin, profile!.leftPx) - firstCellMargin
				: 0;
	const lastCellOutsetPx = table.alignLastCellText
		? (table.rows[0]?.cells.at(-1)?.padding?.right ?? 0) +
			(spacedTextInset(table.rows[0], 'right') ?? 0) +
			(profile?.rightPx ?? 0) / 2
		: 0;

	// Table indent or grid alignment, with the frame anchor retained when a float flows across pages.
	let sideOffsetXPx: number | undefined;
	const xPosition = () => {
		if (sideOffsetXPx !== undefined) return sideOffsetXPx;
		const width = tableFrameWidth(table.widthPx ?? cursor.columnWidthPx, profile);
		if (table.floating) {
			const { xPx } = floatingTablePosition(cursor, table.floating, width, 0);
			return xPx - cursor.page.marginLeftPx - cursor.column.xPx;
		}
		if (table.mirrored) return mirroredTableX(table, cursor.columnWidthPx, profile);
		// A table wider than the text column still aligns: it overhangs the margins (#387).
		return table.alignment === 'center'
			? (cursor.columnWidthPx - width) / 2
			: table.alignment === 'right'
				? cursor.columnWidthPx - width + lastCellOutsetPx
				: (table.indentPx ?? 0) - legacyBorderOffset;
	};

	if (!profile && table.rows.some((row) => row.cells.some((cell) => cell.borders)))
		note(
			'Ordinary table border occupancy remains approximate for missing edges, non-solid or conflicting shared borders and changing row grids.',
		);

	// Rows share their inner borders, as groupHeight counts them.
	let rowLayouts: RowLayout[] | undefined;
	const tableRows = () =>
		(rowLayouts ??= table.rows.map((row) =>
			layoutRow(row, cursor.columnWidthPx, measurer, () => {}),
		));
	// The floating table that follows in the flow, anchored lower on this page, also pushes the
	// whole table below it when the table's rows would reach it and it fits there (M-126:
	// page-anchored w:tblpY under a full-page form; probes R-flottant-page-haut-2/-3: Word starts the
	// table under the float, or sends the float and its anchor to the next page when the table no
	// longer fits).
	const rowsReach = (gapPx: number) => {
		const rows = tableRows();
		for (let count = 1; count <= rows.length; count++)
			if (groupHeight(rows.slice(0, count)) > gapPx + 1e-6) return true;
		return false;
	};
	const fitsBelow = (bottomPx: number) =>
		bottomPx - cursor.page.marginTopPx + groupHeight(tableRows()) <=
		cursor.y + cursor.remainingHeightPx() + 1e-6;
	// Word moves an in-flow table below an overlapping text frame or wrapped picture (3266: a
	// header logo, wrapTight, reaches 17 pt into the body; Word starts the full-width table under
	// it, at 87.5 pt for a logo box ending at 89 pt and an unedited polygon ending at 87.2 pt), a
	// picture with an authored polygon below that polygon, as its text does. It can place the
	// table beside a floating table when there is enough room (#595).
	// The fragments a table continues with on later pages clear that page's wrapped objects too
	// (3266 p. 2: the header logo again; Word starts the continued table under it, 15.5 pt lower).
	// Whether the next page has no more room for the table than this one below its wrapped objects.
	let noMoreRoom = false;
	const bottomOf = (ex: Exclusion) =>
		ex.contour ? Math.max(...ex.contour.vertices.map((point) => point.y)) : ex.yPx + ex.heightPx;
	const moveBelowWrappedObjects = (wholeTable = false) => {
		const fromTop = cursor.atColumnTop && cursor.page.columns.length === 1;
		const passed: Exclusion[] = [];
		const pageExclusions = exclusions?.(cursor.page.index);
		if (!table.floating && pageExclusions?.length) {
			const tableWidth = tableFrameWidth(table.widthPx ?? cursor.columnWidthPx, profile);
			const columnLeft = cursor.page.marginLeftPx + cursor.column.xPx;
			for (let guard = 0; guard < 8; guard++) {
				const tableTop = cursor.page.marginTopPx + cursor.y;
				const tableLeft = columnLeft + xPosition();
				const tableRight = tableLeft + tableWidth;
				const across = (ex: Exclusion) =>
					ex.topAndBottom || (ex.xPx < tableRight - 1e-6 && ex.xPx + ex.widthPx > tableLeft + 1e-6);
				const blocker =
					pageExclusions.find(
						(ex) => ex.yPx < tableTop + 1 && bottomOf(ex) > tableTop + 1e-6 && across(ex),
					) ??
					(wholeTable
						? pageExclusions.find(
								(ex) =>
									ex.fromTable &&
									ex.tableId === keeps?.nextFloatingTableId &&
									ex.yPx >= tableTop + 1 &&
									across(ex) &&
									rowsReach(ex.yPx - tableTop) &&
									fitsBelow(bottomOf(ex)),
							)
						: undefined);
				if (blocker?.tableId && blocker.yPx >= tableTop + 1)
					cursor.tablesPushedByFloat.set(blocker.tableId, cursor.page.index);
				if (!blocker) break;
				const rightStart = blocker.xPx + blocker.widthPx - columnLeft;
				// So does a picture that rises from a later paragraph over the table, wrapped beside the
				// text (R-ancre-negative N2/N5: a 113.6 pt table under a square picture 51.4 pt above its
				// paragraph starts where the text beside the picture would; 4020's header table); a
				// table too wide for the room beside it goes under the picture (N3).
				const besideRaised = blocker.raised && !blocker.topAndBottom;
				if (
					(blocker.fromTable || besideRaised) &&
					rightStart + tableWidth <= cursor.columnWidthPx + 1e-6
				) {
					sideOffsetXPx = rightStart;
					break;
				}
				const belowY = bottomOf(blocker) - cursor.page.marginTopPx;
				if (belowY <= cursor.y + 1e-6) break;
				cursor.advanceTo(belowY);
				passed.push(blocker);
			}
		}
		// The next page starts below the same objects when they stand in its header.
		const next = fromTop && passed.length ? exclusions?.(cursor.page.index + 1) : undefined;
		noMoreRoom =
			passed.every(
				(ex) =>
					!ex.anchorParagraphId &&
					!ex.tableId &&
					next?.some(
						(other) => Math.abs(bottomOf(other) - bottomOf(ex)) < 1 && !other.anchorParagraphId,
					),
			) && passed.length > 0;
	};

	const layoutRow = (
		row: LayoutTableRow,
		width: number,
		m: TextMeasurer,
		n: (message: string) => void,
		remaining?: import('./result').LayoutParagraphBox[][],
		sourceRow = row,
	) =>
		layoutBorderedRow(
			deferRotatedCellText(row, sourceRow),
			activeBorders ? (table.widthPx ?? width) : width,
			m,
			n,
			profile,
			remaining,
			nativeFragments.get(sourceRow) ?? false,
			drawingSizePage(cursor.page, cursor.page.index + 1),
		);
	const groupHeight = (rows: readonly RowLayout[]) =>
		rows.reduce(
			(height, row, index) =>
				height + row.heightPx - (index + 1 < rows.length ? (row.borderBottomPx ?? 0) : 0),
			0,
		);
	moveBelowWrappedObjects(true);
	// One anchored to the text keeps its w:tblpY below the anchor paragraph, and moves with that
	// paragraph to the next page when its first row cannot start on this one below the offset
	// (M-115 p. 3: w:tblpY 238 twips, a full-width table that cannot fit under the last line of
	// page 2; Word starts it 11.9 pt below the body top of page 3, and the text after it follows).
	if (
		table.floating &&
		table.floating.relativeFromV === 'paragraph' &&
		!table.floating.alignV &&
		table.floating.offsetYPx > 0 &&
		table.rows[0]
	) {
		const offset = table.floating.offsetYPx;
		const first = table.rows[0];
		const firstLayout = layoutRow(first, cursor.columnWidthPx, measurer, note);
		const minimum =
			first.heightRule === 'exact'
				? firstLayout.heightPx
				: Math.min(rowStartHeight(first, firstLayout), firstLayout.heightPx);
		if (!cursor.atColumnTop && offset + minimum > cursor.remainingHeightPx() + 1e-6)
			cursor.newPage();
		cursor.advanceTo(cursor.y + offset);
	}
	// An all-header table moves as a group before falling back to ordinary row pagination.
	if (firstBodyRow === -1 && !cursor.atColumnTop && !table.allHeaderTableStaysInPlace) {
		const group = table.rows.map((row) => layoutRow(row, cursor.columnWidthPx, measurer, note));
		if (groupHeight(group) > cursor.remainingHeightPx() + 1e-6) cursor.newColumn();
	}
	const fragmentBorders = new TableFragmentBorders();
	const rotatedSources = new WeakMap<LayoutTableRowBox, LayoutTableRow>();
	let fragmentRows: LayoutTableRowBox[] = [];
	const rotatedCells = new WeakMap<LayoutTableRowBox, NonNullable<RowLayout['rotatedCells']>>();
	let fragmentHeight = 0;
	let fragmentClosesColumn = false;
	const frame = table.floating;
	// A margin-relative float starting above the body keeps the body-height row budget. Only
	// its first fragment paints at the offset. Continuations start at the normal body margin.
	let fragmentShift =
		frame?.relativeFromV === 'margin' && !frame.alignV && cursor.atColumnTop
			? Math.max(-cursor.page.marginTopPx, Math.min(0, frame.offsetYPx))
			: 0;
	const footnotes = resolveFootnotes
		? new TableFootnotes(cursor, table, () => fragmentHeight, resolveFootnotes)
		: undefined;

	// A vertical merge can split between its rows, without normal row paragraph keeps.
	const mergedWidowParagraphs = new Set<string>();
	const mergedKeepNextParagraphs = new Set<string>();
	if (!table.rowSplitIgnoresParagraphKeeps) {
		for (const row of table.rows)
			for (const cell of row.cells) {
				if ((cell.rowSpan ?? 1) < 2) continue;
				const hasNestedStory = cell.blocks?.some((block) => block.kind !== 'paragraph');
				for (const [index, paragraph] of cell.paragraphs.entries()) {
					if (widowControlEnabled(paragraph.widowControl)) mergedWidowParagraphs.add(paragraph.id);
					if (paragraph.keepNext && index + 1 < cell.paragraphs.length && !hasNestedStory)
						mergedKeepNextParagraphs.add(paragraph.id);
				}
			}
	}

	// Text of a vertical merge cut at the last break, and whether that break split a row.
	let mergeCarries: MergeCarry[] = [];
	let mergesCut = false;
	// How far down the merges on this page reach, by the index of the fragment's row they end in.
	const mergeReach = new Map<number, number>();
	let rowContinues = false;
	let grownFromPx: number | undefined;
	const toRowBox = (
		layout: RowLayout,
		repeated: boolean,
		source?: LayoutTableRow,
	): LayoutTableRowBox => {
		fragmentHeight += fragmentBorders.remove(fragmentRows.at(-1));
		footnotes?.add(layout, repeated);
		const box: LayoutTableRowBox = {
			yPx: fragmentHeight,
			heightPx: layout.heightPx,
			repeated,
			cells: layout.cells,
			geometry: layout.geometry,
			...(layout.cellTables ? { cellTables: layout.cellTables } : {}),
			...(layout.spacing ? { spacing: layout.spacing } : {}),
			...(layout.marginBottomPx ? { marginBottomPx: layout.marginBottomPx } : {}),
		};
		if (layout.rotatedCells) rotatedCells.set(box, layout.rotatedCells);
		if (source?.cells.some((cell) => cell.textRotation)) rotatedSources.set(box, source);
		for (const cell of repeated ? [] : layout.geometry) {
			if ((cell.mergeRows ?? 1) < 2) continue;
			const last = fragmentRows.length + cell.mergeRows! - 1;
			const bottomPx = fragmentHeight + mergeTextPx(cell, layout);
			mergeReach.set(last, Math.max(mergeReach.get(last) ?? 0, bottomPx));
		}
		fragmentHeight += layout.heightPx;
		fragmentBorders.record(layout.borderBottomPx);
		return box;
	};

	function flushFragment() {
		fragmentHeight += fragmentBorders.restore(fragmentRows.at(-1));
		const splitRow = fragmentRows.at(-1);
		const splitHeight = splitRow?.heightPx ?? 0;
		const cut = cutMergedText(fragmentRows, rowContinues, {
			widowParagraphs: mergedWidowParagraphs,
			keepNextParagraphs: mergedKeepNextParagraphs,
			atColumnTop: cursor.atColumnTop,
			grownFromPx,
		});
		const last = fragmentRows.at(-1);
		const progress =
			last !== undefined &&
			!last.repeated &&
			(!rowContinues ||
				fragmentRows.at(-2)?.repeated === false ||
				last.cells.some((cell) => cell.length));
		// Text that no row took on this page waits for the next one.
		mergeCarries.push(...cut);
		mergesCut ||= cut.length > 0;
		mergeReach.clear();
		fragmentHeight += (splitRow?.heightPx ?? 0) - splitHeight;
		rowContinues = false;
		grownFromPx = undefined;
		if (table.cellSpacing) settleSpacedRows(fragmentRows);
		alignMergedCells(fragmentRows);
		placeRotatedTableCells(fragmentRows, rotatedCells, measurer, note);
		layOutRotatedCellText(fragmentRows, rotatedSources, measurer, note);
		if (!fragmentRows.length) {
			footnotes?.holdFragment();
			return;
		}
		const xPx = xPosition();
		const box: LayoutTableBox = {
			kind: 'table',
			blockId: table.id,
			...(activeBorders
				? { widthPx: tableFrameWidth(table.widthPx ?? cursor.columnWidthPx, profile) }
				: {}),
			...(xPx ? { xPx } : {}),
			yPx: 0,
			heightPx: fragmentHeight,
			rows: fragmentRows,
			...(table.mirrored && { mirrored: true as const }),
		};
		footnotes?.holdFragment();
		cursor.place(box, Math.max(0, fragmentHeight + fragmentShift), fragmentShift, progress);
		footnotes?.flushed();
		if (fragmentClosesColumn) cursor.advanceTo(cursor.y + cursor.remainingHeightPx());
		fragmentRows = [];
		fragmentHeight = 0;
		fragmentShift = 0;
		fragmentClosesColumn = false;
	}
	// Header rows repeat only once the table's own header rows are placed: a header row that moves
	// to the next page is drawn there once, not also as its own repeat (#324).
	let headersPlaced = headerRows.length === 0;
	const repeatedGroupMinimum = new Map<number, number>();
	// An object at the top of every page (a picture in the header) leaves the table less than a whole
	// column each time: a row that fits on none of them stays on a page without more room than the last.
	let roomPx = 0;
	let emptyRoomPx = -1;
	function startNewFragment() {
		flushFragment();
		cursor.newColumn();
		moveBelowWrappedObjects();
		const nextRoomPx = cursor.remainingHeightPx();
		if (cursor.followsEmptyColumn && nextRoomPx <= roomPx + 1e-6) emptyRoomPx = nextRoomPx;
		noMoreRoom ||= nextRoomPx <= emptyRoomPx + 1e-6;
		roomPx = nextRoomPx;
		if (headersPlaced) addHeaders();
	}
	function addHeaders() {
		const firstBody = table.rows[firstBodyRow];
		if (!headerRows.length || !firstBody) return;
		const width = cursor.columnWidthPx;
		const knownMinimum = repeatedGroupMinimum.get(width);
		// The column below the objects at its top.
		const room = cursor.columnHeightPx - cursor.usedColumnHeightPx;
		if (knownMinimum !== undefined && knownMinimum > room + 1e-6) return;
		const headers = headerRows.map((row) => layoutRow(row, width, measurer, note));
		if (knownMinimum === undefined) {
			const body = layoutRow(firstBody, width, measurer, note);
			// A long first body row does not determine repetition for every later row.
			// Suppress the header group only when it crowds out even the minimum body height.
			const minimum = Math.max(
				body.minimumHeightPx ?? 0,
				Math.min(firstRowLine(body), body.heightPx),
			);
			const reserved = groupHeight(headers) - (headers.at(-1)?.borderBottomPx ?? 0);
			repeatedGroupMinimum.set(width, reserved + minimum);
			if (reserved + minimum > room + 1e-6) return;
		}
		for (const [index, header] of headers.entries())
			fragmentRows.push(toRowBox(header, true, headerRows[index]));
	}

	const continuedRow = (row: LayoutTableRow): LayoutTableRow => ({
		...(row.heightRule === 'exact' ? { ...row, heightPx: 0, heightRule: 'atLeast' as const } : row),
		cells: row.cells.map(({ verticalAlign: _align, ...cell }) => cell),
	});

	function placeRow(
		row: LayoutTableRow,
		initial: RowLayout,
		cantSplit: boolean,
		isHeader: boolean,
		keepNext: TableKeepNext | undefined,
		followingHeight: () => number,
		oversizedFloatingKeep: boolean,
	) {
		// An exact height is never split: a row taller than the page runs past its bottom (p05).
		const canSplitOversized =
			oversizedCantSplitRow !== 'clip' && !isHeader && row.heightRule !== 'exact';
		let firstFragment = true;
		const settled = (layout: RowLayout): RowLayout =>
			mergesCut
				? settleMergedRow(
						layout,
						mergeCarries,
						mergeReach.has(fragmentRows.length)
							? mergeReach.get(fragmentRows.length)! - fragmentHeight
							: undefined,
						row.heightRule === 'exact',
					)
				: layout;
		// The rest of the row at the width of this column, with the text of merges that end in it.
		// Its turned text stays with its first part.
		const reflowed = (rest: RowLayout): RowLayout => {
			const { rotatedCells: _turned, ...layout } = layoutRow(
				continuedRow(row),
				cursor.columnWidthPx,
				measurer,
				note,
				rest.cells,
				row,
			);
			return withRestOfMerges(layout, rest, row);
		};
		const putRow = (layout: RowLayout) => {
			mergeCarries = [];
			fragmentRows.push(toRowBox(layout, false, firstFragment ? row : undefined));
			firstFragment = false;
		};
		// A row that only grew for a merge ends here when the merge's text all fits above the break.
		const endsAboveBreak = (after: RowLayout | null): boolean => {
			if (!after || after.cells.some((cell) => cell.length)) return false;
			flushFragment();
			return !mergeCarries.length;
		};
		let remainingRow: RowLayout | null = initial;
		// What is left of the row, in a column where nothing of it was placed yet.
		const movedOn = (rest: RowLayout, previousWidth: number): RowLayout =>
			previousWidth === cursor.columnWidthPx
				? rest
				: firstFragment
					? layoutRow(row, cursor.columnWidthPx, measurer, note)
					: reflowed(rest);
		// Whether moving the row on would not give it more room.
		const atTop = () =>
			(cursor.atColumnTop || noMoreRoom) && fragmentRows.every((item) => item.repeated);
		const ownLines = (layout: RowLayout, merges = layout) =>
			layout.cells.some((cell, index) => cell.length && !runsThroughRows(merges, index));
		// The text of a merge that runs on through the rows below is no progress of this row, unless
		// the row has no other text and the merge keeps a line here.
		const keepsPart = (rest: RowLayout, before: RowLayout, cut: number): boolean =>
			ownLines(before) ||
			(!ownLines(rest, before) &&
				before.cells.some(
					([box]) =>
						box && box.yPx + (box.lines[0]?.heightPx ?? 0) <= cut + PAGE_BOTTOM_TOLERANCE_PX,
				));
		// Whether a cell that no merge goes through keeps no line here.
		const leavesCellBehind = (before: RowLayout): boolean =>
			before.cells.some((cell) => cell.length) &&
			before.cells.some(
				(cell, index) =>
					!cell.length &&
					initial.cells[index]?.length &&
					!row.cells[index]?.rowSpan &&
					row.cells[index]?.verticalMerge !== 'continue',
			);
		const roomPx = () => Math.max(0, cursor.remainingHeightPx() - fragmentHeight);
		// Whether the text of a merge that ends in this row has no line above the end of the page.
		const mergeKeepsNoLine = () =>
			fragmentRows.some((item, at) =>
				item.geometry?.some(({ mergeRows = 1 }, cell) => {
					const box = item.cells[cell]?.[0];
					return (
						mergeRows > 1 &&
						at + mergeRows === fragmentRows.length + 1 &&
						box &&
						item.yPx + box.yPx + (box.lines[0]?.heightPx ?? 0) >
							fragmentHeight + roomPx() + PAGE_BOTTOM_TOLERANCE_PX
					);
				}),
			);
		const noteTooTall = () =>
			note(
				'A table row cannot fit a line in an empty page/column and was placed without splitting.',
			);
		const linesTooTall = (rest: RowLayout, room: number) => {
			const cuts = firstLineCuts(rest, room);
			if (cuts) noteTooTall();
			return cuts;
		};
		// Leaves a part of the row here; returns the rest, in the next column.
		const goOn = (before: RowLayout, after: RowLayout | null, reflow = false) => {
			putRow(before);
			rowContinues = Boolean(after);
			if (!after || endsAboveBreak(after)) return null;
			const previousWidth = cursor.columnWidthPx;
			startNewFragment();
			return reflow || previousWidth !== cursor.columnWidthPx ? reflowed(after) : after;
		};
		// For a row that no other column has more room for: as much as fits, and a line of each cell.
		const placeAtTop = (rest: RowLayout): RowLayout | null => {
			const room = roomPx();
			const lines = linesTooTall(rest, room);
			const { before, after } = splitRowAtHeight(
				rest,
				room,
				lines?.map((cut) => Math.max(cut, room)),
			);
			if (ownLines(before)) return goOn(before, after);
			noteTooTall();
			return goOn(rest, null);
		};
		while (remainingRow) {
			fragmentHeight += fragmentBorders.remove(fragmentRows.at(-1));
			// The text of a merge that ends in this row may not fit this page either.
			const own: RowLayout = remainingRow;
			remainingRow = settled(own);
			if (cursor.mustPlace && fragmentRows.every((item) => item.repeated)) {
				remainingRow = placeAtTop(remainingRow);
				continue;
			}
			const keeps =
				paragraphKeeps &&
				cursor.page.columns.length === 1 &&
				cursor.column.startYPx === undefined &&
				Math.abs(cursor.remainingHeightPx() - (cursor.columnHeightPx - cursor.usedColumnHeightPx)) <
					1e-6
					? paragraphKeeps
					: undefined;
			if (hasParagraphKeeps && !keeps && !keepWarning) {
				note(
					'Table-cell keep-lines pagination remains approximate outside the measured ordinary automatic two-cell, top-aligned, single-column, note-free row with direct exact-spaced paragraphs, zero paragraph spacing and widow control off.',
				);
				keepWarning = true;
			}
			if (
				keeps &&
				own === initial &&
				!cursor.atColumnTop &&
				!atTop() &&
				keeps.startupMinimum(remainingRow) > cursor.remainingHeightPx() - fragmentHeight + 1e-6
			) {
				startNewFragment();
				continue;
			}
			const minimum = cantSplit
				? Math.min(remainingRow.heightPx, cursor.columnHeightPx)
				: firstRowLine(remainingRow);
			if (fragmentRows.every((item) => item.repeated)) {
				const width = cursor.columnWidthPx;
				cursor.advancePastFootnotes(fragmentHeight + (Number.isFinite(minimum) ? minimum : 0));
				if (width !== cursor.columnWidthPx) {
					remainingRow = movedOn(own, width);
					if (fragmentRows.length) {
						fragmentRows = [];
						fragmentHeight = 0;
						addHeaders();
					}
					continue;
				}
			}
			if (
				own === initial &&
				remainingRow.mergedMinimum &&
				!atTop() &&
				remainingRow.heightPx > roomPx() + 1e-6 &&
				mergeKeepsNoLine()
			) {
				// Word takes the row along with the text that grows it.
				startNewFragment();
				remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
				continue;
			}
			if (footnotes && !keeps) {
				const lines = atTop() ? linesTooTall(remainingRow, roomPx()) : undefined;
				const selected = footnotes.choose(remainingRow, cantSplit);
				if (selected) {
					if (selected.layout === remainingRow) {
						putRow(remainingRow);
						remainingRow = null;
						continue;
					}
					const cuts = new Map(
						[...(selected.paragraphCuts ?? [])].map(([id, cut]) => [id, cut + 1e-6]),
					);
					remainingRow.cells.forEach(([box], index) => {
						if (box && cuts.size && lines?.[index]) cuts.set(box.blockId, lines[index]);
					});
					const { before, after } = splitRowAtHeight(
						remainingRow,
						selected.cut + 1e-6,
						remainingRow.cells.map((_, index) =>
							Math.max((selected.cellCuts?.[index] ?? selected.cut) + 1e-6, lines?.[index] ?? 0),
						),
						cuts.size ? cuts : undefined,
					);
					if (own === initial && !atTop() && leavesCellBehind(before)) {
						startNewFragment();
						remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
						continue;
					}
					if (lines || keepsPart(remainingRow, before, selected.cut)) {
						// Independent inner stories resume at different tokens; source reflow restores each
						// cell origin and places following direct text after the longest continuation.
						remainingRow = goOn(before, after, Boolean(selected.paragraphCuts));
						continue;
					}
					if (atTop()) {
						remainingRow = placeAtTop(remainingRow);
						continue;
					}
				}
				if ((fragmentRows.length || !cursor.atColumnTop) && !(noMoreRoom && atTop())) {
					const previousWidth = cursor.columnWidthPx;
					startNewFragment();
					remainingRow = movedOn(own, previousWidth);
					continue;
				}
			}
			const remaining = cursor.remainingHeightPx() - fragmentHeight;
			const fresh = atTop();
			const nextHeight = keepNext?.trailsRow && !cantSplit ? followingHeight() : 0;
			let cut = Math.min(remaining, remainingRow.heightPx);
			// A row that splits anyway moves each cell's chain in that cell only.
			const keepCellCuts =
				keepNext && !cantSplit && remainingRow.heightPx > remaining + 1e-6
					? keepNext.cellCuts(remainingRow, remaining, nextHeight, fresh || oversizedFloatingKeep)
					: undefined;
			if (
				!keepCellCuts &&
				keepNext &&
				!cantSplit &&
				remainingRow.heightPx + nextHeight > remaining + 1e-6
			) {
				cut = keepNext.cut(remainingRow, remaining, nextHeight, fresh || oversizedFloatingKeep);
			}
			// A rule that belongs to the row below may run past the bottom margin.
			const overhangPx = Math.min(
				remainingRow.spacing ? 0 : borrowedBottomPx(row.cells, remainingRow.borderBottomPx ?? 0),
				remainingRow.heightPx - remaining,
			);
			if (
				remainingRow.heightPx - Math.max(0, overhangPx) <= remaining + PAGE_BOTTOM_TOLERANCE_PX &&
				cut + Math.max(0, overhangPx) >= remainingRow.heightPx - PAGE_BOTTOM_TOLERANCE_PX
			) {
				putRow(remainingRow);
				remainingRow = null;
				continue;
			}
			if (cantSplit) {
				if ((fragmentRows.length || !cursor.atColumnTop) && !(noMoreRoom && atTop())) {
					startNewFragment();
					remainingRow = settled(layoutRow(row, cursor.columnWidthPx, measurer, note));
				}
				const noteWidth = cursor.columnWidthPx;
				cursor.advancePastFootnotes(
					fragmentHeight + Math.min(remainingRow.heightPx, cursor.columnHeightPx),
				);
				if (noteWidth !== cursor.columnWidthPx) {
					remainingRow = settled(layoutRow(row, cursor.columnWidthPx, measurer, note));
					if (fragmentRows.length) {
						fragmentRows = [];
						fragmentHeight = 0;
						addHeaders();
					}
				}
				let freshRemaining = cursor.remainingHeightPx() - fragmentHeight;
				// Word leaves the repeated header rows off a page whose unsplittable row does not
				// fit below them (measured, `table-word-layout` p03, p30 and p31).
				const omitHeaders =
					remainingRow.heightPx > freshRemaining + 1e-6 &&
					fragmentRows.length > 0 &&
					fragmentRows.every((item) => item.repeated);
				if (omitHeaders) {
					fragmentRows = [];
					fragmentHeight = 0;
					freshRemaining = cursor.remainingHeightPx();
				}
				if (remainingRow.heightPx > freshRemaining) {
					if (canSplitOversized) {
						cantSplit = false;
						continue;
					}
					note('A table row marked "keep row together" is taller than an empty page/column.');
				}
				putRow(remainingRow);
				// Word starts the following content in the next column when a whole row displaces
				// its repeated headers, even if the row paints above the bottom of the column.
				fragmentClosesColumn = omitHeaders;
				remainingRow = null;
				continue;
			}
			// Word moves a row whole if its minimum or exact height does not fit in the space left.
			if (
				own === initial &&
				!fresh &&
				(row.heightRule === 'exact'
					? initial.heightPx
					: initial.mergedMinimum
						? 0
						: (initial.minimumHeightPx ?? 0)) >
					remaining + 1e-6
			) {
				startNewFragment();
				remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
				continue;
			}
			const paragraphCuts = keeps?.cuts(
				remainingRow,
				cut,
				cursor.atColumnTop && fragmentRows.length === 0,
			);
			const widowCut =
				paragraphCuts || table.rowSplitIgnoresParagraphKeeps
					? undefined
					: widowControlCut(row, remainingRow, cut);
			const widowCellCuts =
				widowCut === undefined ? undefined : widowControlCellCuts(row, remainingRow, cut);
			const rowCut = widowCellCuts ? cut : Math.min(cut, widowCut ?? Infinity);
			const lines = fresh && !paragraphCuts ? linesTooTall(remainingRow, remaining) : undefined;
			let { before, after } = splitRowAtHeight(
				remainingRow,
				Math.max(0, rowCut),
				widowCellCuts || keepCellCuts || lines
					? remainingRow.cells.map((_, index) =>
							Math.max(
								lines?.[index] ?? 0,
								Math.min(cut, widowCellCuts?.[index] ?? rowCut, keepCellCuts?.[index] ?? Infinity),
							),
						)
					: undefined,
				paragraphCuts,
			);
			// An oversized row still keeps widows and orphans when its earlier lines fit on this page.
			// Release the rule at the top only if otherwise the table would make no progress.
			if (
				fresh &&
				widowCut !== undefined &&
				widowCut < cut &&
				!before.cells.some((cell) => cell.length)
			)
				({ before, after } = splitRowAtHeight(remainingRow, Math.max(0, cut)));
			// Word moves a row whole when one of its cells keeps no line on this page while another
			// cell does (measured: a single-spaced cell beside cells with space after).
			if (own === initial && !fresh && leavesCellBehind(before)) {
				startNewFragment();
				remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
				continue;
			}
			const placedPart = lines !== undefined || keepsPart(remainingRow, before, cut);
			if (!placedPart && fresh) {
				remainingRow = placeAtTop(remainingRow);
				continue;
			}
			grownFromPx = remainingRow.mergedMinimum && (remainingRow.own?.minimumHeightPx ?? 0);
			if (placedPart) {
				remainingRow = goOn(before, after, Boolean(paragraphCuts || nativeFragments.get(row)));
				continue;
			}
			const previousWidth = cursor.columnWidthPx;
			rowContinues = false;
			startNewFragment();
			// A row that moves whole to the next page is that row again, not a continuation: it keeps
			// its minimum height and the space before its first paragraphs (#407).
			// A row that moves whole to the next page keeps its merge span (a split tail has none).
			remainingRow =
				own === initial
					? layoutRow(row, cursor.columnWidthPx, measurer, note)
					: movedOn(own, previousWidth);
		}
	}

	const merged = new MergedRowPlan(table.rows);
	let overflowingKeepColumn: import('./result').LayoutColumnBox | undefined;
	// A floating table splits where the page ends whatever keeps its paragraphs carry, between its
	// rows and inside them (R-flottant-garder-suivant: every cell paragraph keepNext, wide, narrow
	// or cantSplit rows; M-130 p. 2: Word ends the second of two full-width floating tables after
	// its third row at the bottom of the page).
	const rowKeeps = table.rows.map((row) =>
		table.floating || keeps?.floatingRows
			? undefined
			: tableKeepNext(row, !keeps?.releaseRowLinks, !table.rowSplitIgnoresParagraphKeeps),
	);
	const lastRow = table.rows.at(-1);
	const lastKeep = rowKeeps.at(-1);
	const linksToFollowing =
		keeps?.releaseRowLinks && lastRow ? tableKeepNext(lastRow)?.trailsRow : lastKeep?.trailsRow;
	const followingHeights = new Map<number, number>();
	const followingHeightAtWidth = () => {
		const width = cursor.columnWidthPx;
		const cached = followingHeights.get(width);
		if (cached !== undefined) return cached;
		const height = keeps?.followingHeight() ?? 0;
		followingHeights.set(width, height);
		return height;
	};
	const followingChainHeights = new Map<number, number>();
	const followingOverflows = () => {
		if (table.floating || !linksToFollowing) return false;
		// Word's legacy mode keeps the oversized chain that reached the table going after it, so the
		// paragraphs it links to flow on below the last row even when they would fit a page (#692).
		if (keeps?.releaseRowLinks) return true;
		const width = cursor.columnWidthPx;
		let height = followingChainHeights.get(width);
		if (height === undefined) {
			height = followingHeightAtWidth();
			if (height && (lastKeep?.wholeRow || (lastRow?.cantSplit && lastKeep?.trailsRow))) {
				let start = table.rows.length - 1;
				while (start > 0) {
					const prior = rowKeeps[start - 1];
					if (!prior?.wholeRow && !(table.rows[start - 1]?.cantSplit && prior?.trailsRow)) break;
					start--;
				}
				const measureRow = (source: LayoutTableRow) => layoutRow(source, width, measurer, () => {});
				height +=
					keptRowsHeight({
						table,
						start,
						first: measureRow(table.rows[start]!),
						rowKeeps,
						measureRow,
					}) + (keeps?.precedingHeightPx ?? 0);
			}
			followingChainHeights.set(width, height);
		}
		return height > cursor.physicalColumnHeightPx + 1e-6;
	};
	// Keep the row chain intact when the combined chain cannot fit a fresh column.
	const followingKeepHeight = () => (followingOverflows() ? 0 : followingHeightAtWidth());
	for (const [index, source] of table.rows.entries()) {
		if (fragmentClosesColumn) startNewFragment();
		merged.plan(index, cursor.columnWidthPx, (candidate) =>
			layoutRow(candidate, cursor.columnWidthPx, measurer, () => {}),
		);
		const row = merged.effective(source);
		if (row !== source) nativeFragments.set(row, nativeFragments.get(source) ?? false);
		let layout = layoutRow(row, cursor.columnWidthPx, measurer, note);
		const keepNext = rowKeeps[index];
		const isHeader = headerRows.includes(source);
		// Word never splits a header row, not even in a table whose rows are all header rows.
		const cantSplit =
			Boolean(row.cantSplit) || isHeader || firstBodyRow === -1 || row.heightRule === 'exact';
		const hasKeepNext = keepNext?.wholeRow || (cantSplit && keepNext?.trailsRow);
		const followingHeight = () => {
			const next = table.rows[index + 1];
			if (!next) return followingKeepHeight();
			const nextLayout = layoutRow(next, cursor.columnWidthPx, measurer, () => {});
			return Math.max(0, rowStartHeight(next, nextLayout) - (layout.borderBottomPx ?? 0));
		};
		if (!hasKeepNext) overflowingKeepColumn = undefined;
		let oversizedFloatingKeep = Boolean(table.floating && overflowingKeepColumn === cursor.column);
		if (hasKeepNext && overflowingKeepColumn !== cursor.column) {
			const remaining = cursor.remainingHeightPx() - fragmentHeight;
			const chainHeight = keptRowsHeight({
				table,
				start: index,
				first: layout,
				rowKeeps,
				measureRow: (next) => layoutRow(next, cursor.columnWidthPx, measurer, () => {}),
				headerCount: headerRows.length,
				followingHeight: followingKeepHeight,
				// A repeating header can stay with the first fragment of a long body row.
				stopBefore: (nextIndex, nextLayout, height, borderBottom) => {
					const nextRow = table.rows[nextIndex]!;
					const roomForNext = remaining - height + borderBottom;
					return (
						headerRows.length > 0 &&
						nextIndex === firstBodyRow &&
						!nextRow.cantSplit &&
						nextRow.heightRule !== 'exact' &&
						!rowKeeps[nextIndex] &&
						nextLayout.heightPx > roomForNext &&
						roomForNext > 0 &&
						(nextLayout.minimumHeightPx ?? 0) <= roomForNext &&
						firstRowLine(nextLayout) <=
							((table.rowSplitIgnoresParagraphKeeps
								? undefined
								: widowControlCut(nextRow, nextLayout, roomForNext)) ?? roomForNext)
					);
				},
			});
			const canMove = !cursor.atColumnTop || fragmentRows.some((item) => !item.repeated);
			if (chainHeight > remaining + 1e-6) {
				// A floating table already falling back to paginated flow can start a splittable
				// keep chain here when the whole chain cannot fit in a fresh column.
				oversizedFloatingKeep = Boolean(
					table.floating && !cantSplit && chainHeight > cursor.columnHeightPx + 1e-6,
				);
				// Before mode 15 a keepNext chain that reached the table counts too: Word ignores the
				// whole chain when it cannot fit a page (R-keepnext-tableau-36, mode 14: a chain running
				// from the top of the page through the table and its followers leaves the table where it
				// starts). Mode 15 still moves the kept rows (keepnext-tables compat15 control).
				const precedingPx =
					table.rowSplitIgnoresParagraphKeeps &&
					index === 0 &&
					fragmentRows.every((item) => item.repeated)
						? (keeps?.precedingHeightPx ?? 0)
						: 0;
				if (chainHeight + precedingPx > cursor.columnHeightPx + 1e-6) {
					// Word starts an oversized chain of table rows wherever the first row fits.
					overflowingKeepColumn = cursor.column;
				} else if (canMove) {
					const previousWidth = cursor.columnWidthPx;
					startNewFragment();
					if (cursor.columnWidthPx !== previousWidth)
						layout = layoutRow(row, cursor.columnWidthPx, measurer, note);
				}
			}
		}
		if (
			layout.heightPx > cursor.remainingHeightPx() &&
			!nativeFragments.get(row) &&
			row.cells.some((cell) =>
				cell.blocks?.some((block) => block.kind === 'table' && block.rows.length > 1),
			)
		)
			note(
				'Nested physical border edges at page cuts remain approximate outside automatic, top-aligned tables with two or more two-cell, note-free rows, direct paragraphs and complete shared borders.',
			);

		if (
			activeBorders &&
			layout.heightPx > cursor.remainingHeightPx() &&
			row.cells.some(
				(cell) =>
					(!measuredNoteReferences(row.cells.flatMap(cellParagraphs)) ||
						!independentNoteStories(cell)) &&
					cell.blocks?.some((block) => block.kind === 'table') &&
					cellParagraphs(cell).some((p) => p.footnotes?.length),
			)
		)
			note(
				'Independent inner-cell continuation around nested note references remains approximate when an enclosing bordered row splits.',
			);
		placeRow(row, layout, cantSplit, isHeader, keepNext, followingHeight, oversizedFloatingKeep);
		if (index === headerRows.length - 1) headersPlaced = true;
	}
	flushFragment();
	return followingOverflows();
}

/** Plan row cuts with ordinary table pagination before placing the physical floating fragments. */
function paginateFloatingRows(
	cursor: PageCursor,
	table: LayoutTable,
	measurer: TextMeasurer,
	topPx: number,
	bottomPx: number,
): (LayoutTableBox | undefined)[] | undefined {
	const { page, columnWidthPx } = cursor;
	const { marginTopPx, marginBottomPx } = page;
	if (topPx < marginTopPx || bottomPx <= marginTopPx) return undefined;
	const scratch = new PageCursor(
		[],
		{
			widthPx: columnWidthPx,
			heightPx: page.heightPx,
			marginTopPx,
			marginBottomPx,
			marginLeftPx: 0,
			marginRightPx: 0,
		},
		{ count: 1, gapPx: 0 },
		0,
		undefined,
		{ pageIndex: 0, heightPx: bottomPx - marginTopPx },
	);
	scratch.advanceTo(topPx - marginTopPx);
	placeTable(scratch, table, measurer, () => {}, undefined, 'split', {
		followingHeight: () => 0,
		floatingRows: true,
	});
	const fragments = scratch.pages.map((item) =>
		item.columns[0]?.blocks.find((block): block is LayoutTableBox => block.kind === 'table'),
	);
	const fits = fragments.every(
		(fragment, index) =>
			!fragment ||
			fragment.yPx + fragment.heightPx <=
				(index === 0 ? bottomPx : page.heightPx - marginBottomPx) - marginTopPx + 1e-6,
	);
	return fits ? fragments : undefined;
}
