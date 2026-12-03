import { reflowNestedFragments } from './nested-fragment-edges';
import { tableParagraphKeeps } from './table-paragraph-keeps';
import { widowControlCut } from './table-widow-cuts';
import { tableKeepNext, type TableKeepNext } from './table-keep-next';
import { independentNoteStories, measuredNoteReferences } from './table-note-stories';
import { layoutBorderedRow, TableFragmentBorders } from './table-border-layout';
import { nestedFrameProfile } from './nested-frame-profile';
import { cellParagraphs } from './table-cell-layout';
import { TableFootnotes } from './table-footnotes';
import type { ReferenceFootnotes } from './reference-footnotes';
import { PageCursor } from './page-cursor';
import { alignMergedCells, MergedRowPlan } from './table-merged-rows';
import { deferRotatedCellText, layOutRotatedCellText } from './table-rotated-text';
import { splitRowAtHeight, type RowLayout } from './table-layout';
import { resolveTableAutofit } from './table-autofit';
import { placeFloatingTable } from './flow-floating-table';
import { paragraphFramedTableGroups } from './adapt-table-floating';
import type { TextMeasurer } from './measure';
import type { LayoutTable, LayoutTableRow, OversizedCantSplitRow } from './input';
import type { LayoutTableBox, LayoutTableRowBox } from './result';
import { drawingSizePage } from './float-relative-size';

/**
 * Places a table row by row, splitting a row across a page/column boundary
 * unless it is `cantSplit`, and repeating `tblHeader` rows at the top of
 * every page/column fragment the table continues onto. Each fragment the
 * table touches becomes its own `LayoutTableBox` sharing the table's
 * `blockId`, since a single result box can only live in one column.
 */
export function placeTable(
	cursor: PageCursor,
	source: LayoutTable,
	measurer: TextMeasurer,
	note: (message: string) => void,
	resolveFootnotes?: ReferenceFootnotes,
	oversizedCantSplitRow: OversizedCantSplitRow = 'split',
	followingKeepHeight?: () => number,
	pinnedFloatingTables?: Map<string, { pageIndex: number; yPx: number }>,
	exclusions?: (pageIndex: number) => readonly import('./wrap').Exclusion[] | undefined,
): void {
	const firstCell = source.rows[0]?.cells[0];
	const firstBlock = firstCell?.blocks?.[0] ?? firstCell?.paragraphs[0];
	if (firstBlock?.kind === 'paragraph' && firstBlock.pageBreakBefore && cursor.hasPageContent)
		cursor.newPage();
	// AutoFit columns are sized for the text column the table starts in.
	const table = resolveTableAutofit(source, cursor.columnWidthPx, measurer, note);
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
				index === framedGroups.length - 1 ? followingKeepHeight : undefined,
				pinnedFloatingTables,
				exclusions,
			);
		return;
	}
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
		return;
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

	// Table indent, or alignment of the grid within the column.
	let sideOffsetXPx: number | undefined;
	const xPosition = () => {
		if (sideOffsetXPx !== undefined) return sideOffsetXPx;
		const width =
			(table.widthPx ?? cursor.columnWidthPx) +
			(activeBorders ? (profile!.leftPx + profile!.rightPx) / 2 : 0);
		// A table wider than the text column still aligns: it overhangs the margins (#387).
		return table.alignment === 'center'
			? (cursor.columnWidthPx - width) / 2
			: table.alignment === 'right'
				? cursor.columnWidthPx - width
				: (table.indentPx ?? 0);
	};

	const profile = nestedFrameProfile(table, table.widthPx ?? cursor.columnWidthPx, true);
	const activeBorders =
		profile !== undefined && (profile.leftPx > 0 || profile.rightPx > 0 || profile.bottomPx > 0);
	if (!profile && table.rows.some((row) => row.cells.some((cell) => cell.borders)))
		note(
			'Ordinary table border occupancy remains approximate for missing edges, non-solid or conflicting shared borders and changing row grids.',
		);

	// Word moves an in-flow table below an overlapping text frame. It can place the same
	// table beside a floating table when there is enough room (#595).
	const pageExclusions = exclusions?.(cursor.page.index);
	if (!table.floating && pageExclusions?.length) {
		const tableWidth =
			(table.widthPx ?? cursor.columnWidthPx) +
			(activeBorders ? (profile!.leftPx + profile!.rightPx) / 2 : 0);
		const columnLeft = cursor.page.marginLeftPx + cursor.column.xPx;
		for (let guard = 0; guard < 8; guard++) {
			const tableTop = cursor.page.marginTopPx + cursor.y;
			const tableLeft = columnLeft + xPosition();
			const tableRight = tableLeft + tableWidth;
			const blocker = pageExclusions.find(
				(ex) =>
					(ex.fromTable || ex.fromTextFrame) &&
					ex.yPx < tableTop + 1 &&
					ex.yPx + ex.heightPx > tableTop + 1e-6 &&
					(ex.topAndBottom ||
						(ex.xPx < tableRight - 1e-6 && ex.xPx + ex.widthPx > tableLeft + 1e-6)),
			);
			if (!blocker) break;
			const rightStart = blocker.xPx + blocker.widthPx - columnLeft;
			if (blocker.fromTable && rightStart + tableWidth <= cursor.columnWidthPx + 1e-6) {
				sideOffsetXPx = rightStart;
				break;
			}
			const belowY = blocker.yPx + blocker.heightPx - cursor.page.marginTopPx;
			if (belowY <= cursor.y + 1e-6) break;
			cursor.advanceTo(belowY);
		}
	}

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
	// An all-header table moves as a group before falling back to ordinary row pagination.
	if (firstBodyRow === -1 && !cursor.atColumnTop) {
		const group = table.rows.map((row) => layoutRow(row, cursor.columnWidthPx, measurer, note));
		if (groupHeight(group) > cursor.remainingHeightPx() + 1e-6) cursor.newColumn();
	}
	const fragmentBorders = new TableFragmentBorders();
	const rotatedSources = new WeakMap<LayoutTableRowBox, LayoutTableRow>();
	let fragmentRows: LayoutTableRowBox[] = [];
	let fragmentHeight = 0;
	const footnotes = resolveFootnotes
		? new TableFootnotes(cursor, table, () => fragmentHeight, resolveFootnotes)
		: undefined;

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
		};
		if (source?.cells.some((cell) => cell.textRotation)) rotatedSources.set(box, source);
		fragmentHeight += layout.heightPx;
		fragmentBorders.record(layout.borderBottomPx);
		return box;
	};

	function flushFragment() {
		fragmentHeight += fragmentBorders.restore(fragmentRows.at(-1));
		alignMergedCells(fragmentRows);
		layOutRotatedCellText(fragmentRows, rotatedSources, measurer, note);
		if (!fragmentRows.length) {
			footnotes?.holdFragment();
			return;
		}
		const box: LayoutTableBox = {
			kind: 'table',
			blockId: table.id,
			...(activeBorders
				? {
						widthPx:
							(table.widthPx ?? cursor.columnWidthPx) + (profile!.leftPx + profile!.rightPx) / 2,
					}
				: {}),
			...(xPosition() ? { xPx: xPosition() } : {}),
			yPx: 0,
			heightPx: fragmentHeight,
			rows: fragmentRows,
		};
		footnotes?.holdFragment();
		cursor.place(box, fragmentHeight);
		footnotes?.flushed();
		fragmentRows = [];
		fragmentHeight = 0;
	}
	// Header rows repeat only once the table's own header rows are placed: a header row that moves
	// to the next page is drawn there once, not also as its own repeat (#324).
	let headersPlaced = headerRows.length === 0;
	const repeatedGroupMinimum = new Map<number, number>();
	function startNewFragment() {
		flushFragment();
		cursor.newColumn();
		if (headersPlaced) addHeaders();
	}
	function addHeaders() {
		const firstBody = table.rows[firstBodyRow];
		if (!headerRows.length || !firstBody) return;
		const width = cursor.columnWidthPx;
		const knownMinimum = repeatedGroupMinimum.get(width);
		if (knownMinimum !== undefined && knownMinimum > cursor.columnHeightPx + 1e-6) return;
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
			if (reserved + minimum > cursor.columnHeightPx + 1e-6) return;
		}
		for (const [index, header] of headers.entries())
			fragmentRows.push(toRowBox(header, true, headerRows[index]));
	}

	const continuedRow = (row: LayoutTableRow): LayoutTableRow =>
		row.heightRule === 'exact' ? { ...row, heightPx: 0, heightRule: 'atLeast' } : row;

	const topBorder = (layout: RowLayout) =>
		Math.max(0, ...layout.geometry.map((cell) => cell.borders?.top?.widthPx ?? 0));

	function placeRow(
		row: LayoutTableRow,
		initial: RowLayout,
		cantSplit: boolean,
		isHeader: boolean,
		keepNext: TableKeepNext | undefined,
		followingHeight: () => number,
		oversizedFloatingKeep: boolean,
	) {
		const canSplitOversized = oversizedCantSplitRow !== 'clip' && !isHeader;
		const minimumTopBorder = activeBorders && row.heightRule !== 'exact' ? topBorder(initial) : 0;
		let firstFragment = true;
		const putRow = (layout: RowLayout) => {
			fragmentRows.push(toRowBox(layout, false, firstFragment ? row : undefined));
			firstFragment = false;
		};
		let remainingRow: RowLayout | null = initial;
		while (remainingRow) {
			fragmentHeight += fragmentBorders.remove(fragmentRows.at(-1));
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
				remainingRow === initial &&
				!cursor.atColumnTop &&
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
					remainingRow = layoutRow(
						remainingRow === initial ? row : continuedRow(row),
						cursor.columnWidthPx,
						measurer,
						note,
						remainingRow.cells,
						row,
					);
					if (fragmentRows.length) {
						fragmentRows = [];
						fragmentHeight = 0;
						addHeaders();
					}
					continue;
				}
			}
			if (footnotes && !keeps) {
				const selected = footnotes.choose(remainingRow, cantSplit);
				if (selected) {
					if (selected.layout === remainingRow) {
						putRow(remainingRow);
						remainingRow = null;
						continue;
					}
					const { before, after } = splitRowAtHeight(
						remainingRow,
						selected.cut + 1e-6,
						selected.cellCuts?.map((cut) => cut + 1e-6),
						selected.paragraphCuts
							? new Map([...selected.paragraphCuts].map(([id, cut]) => [id, cut + 1e-6]))
							: undefined,
					);
					putRow(before);
					const previousWidth = cursor.columnWidthPx;
					startNewFragment();
					// Independent inner stories resume at different tokens; source reflow restores each
					// cell origin and places following direct text after the longest continuation.
					remainingRow =
						after && (selected.paragraphCuts || previousWidth !== cursor.columnWidthPx)
							? layoutRow(continuedRow(row), cursor.columnWidthPx, measurer, note, after.cells, row)
							: after;
					continue;
				}
				if (fragmentRows.length || !cursor.atColumnTop) {
					const previousWidth = cursor.columnWidthPx;
					startNewFragment();
					if (previousWidth !== cursor.columnWidthPx)
						remainingRow = layoutRow(
							remainingRow === initial ? row : continuedRow(row),
							cursor.columnWidthPx,
							measurer,
							note,
							remainingRow === initial ? undefined : remainingRow.cells,
							row,
						);
					continue;
				}
			}
			const remaining = cursor.remainingHeightPx() - fragmentHeight;
			const fresh = cursor.atColumnTop && fragmentRows.every((item) => item.repeated);
			const nextHeight = keepNext?.trailsRow && !cantSplit ? followingHeight() : 0;
			let cut = Math.min(remaining, remainingRow.heightPx);
			if (keepNext && !cantSplit && remainingRow.heightPx + nextHeight > remaining + 1e-6) {
				cut = keepNext.cut(remainingRow, remaining, nextHeight, fresh || oversizedFloatingKeep);
			}
			if (remainingRow.heightPx <= remaining && cut >= remainingRow.heightPx) {
				putRow(remainingRow);
				remainingRow = null;
				continue;
			}
			if (cantSplit) {
				if (fragmentRows.length || !cursor.atColumnTop) {
					startNewFragment();
					remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
				}
				const noteWidth = cursor.columnWidthPx;
				cursor.advancePastFootnotes(
					fragmentHeight + Math.min(remainingRow.heightPx, cursor.columnHeightPx),
				);
				if (noteWidth !== cursor.columnWidthPx) {
					remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
					if (fragmentRows.length) {
						fragmentRows = [];
						fragmentHeight = 0;
						addHeaders();
					}
				}
				const freshRemaining = cursor.remainingHeightPx() - fragmentHeight;
				if (remainingRow.heightPx > freshRemaining) {
					if (canSplitOversized) {
						cantSplit = false;
						continue;
					}
					note('A table row marked "keep row together" is taller than an empty page/column.');
				}
				putRow(remainingRow);
				remainingRow = null;
				continue;
			}
			// Word moves a row whole if its minimum or exact height does not fit in the space left.
			if (
				remainingRow === initial &&
				row.heightPx &&
				!fresh &&
				(row.heightRule === 'exact'
					? initial.heightPx
					: row.heightPx + minimumTopBorder + (initial.borderBottomPx ?? 0)) >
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
			// On an empty page a paragraph taller than the page splits regardless of widow control.
			const widowCut =
				paragraphCuts || (cursor.atColumnTop && fragmentRows.every((item) => item.repeated))
					? undefined
					: widowControlCut(row, remainingRow, Math.max(0, cut));
			const { before, after } = splitRowAtHeight(
				remainingRow,
				Math.max(0, Math.min(cut, widowCut ?? Infinity)),
				undefined,
				paragraphCuts,
			);
			if (
				!before.cells.some((cell) => cell.length) &&
				cursor.atColumnTop &&
				fragmentRows.every((row) => row.repeated)
			) {
				note(
					'A table row cannot fit a line in an empty page/column and was placed without splitting.',
				);
				putRow(remainingRow);
				remainingRow = null;
				continue;
			}
			const previousWidth = cursor.columnWidthPx;
			const placedPart = before.cells.some((cell) => cell.length);
			if (placedPart) putRow(before);
			startNewFragment();
			// A row that moves whole to the next page is that row again, not a continuation: it keeps
			// its minimum height and the space before its first paragraphs (#407).
			if (!placedPart && remainingRow === initial) {
				remainingRow = layoutRow(row, cursor.columnWidthPx, measurer, note);
				continue;
			}
			// A row that moves whole to the next page keeps its merge span (a split tail has none).
			remainingRow =
				!placedPart && !paragraphCuts && previousWidth === cursor.columnWidthPx
					? remainingRow
					: after &&
						  (paragraphCuts || previousWidth !== cursor.columnWidthPx || nativeFragments.get(row))
						? layoutRow(continuedRow(row), cursor.columnWidthPx, measurer, note, after.cells, row)
						: after;
		}
	}

	const merged = new MergedRowPlan(table.rows);
	let overflowingKeepColumn: import('./result').LayoutColumnBox | undefined;
	const rowKeeps = table.rows.map(tableKeepNext);
	for (const [index, source] of table.rows.entries()) {
		merged.plan(
			index,
			(candidate, owner) =>
				layoutRow(candidate, cursor.columnWidthPx, measurer, () => {}, undefined, owner),
			cursor.remainingHeightPx() - fragmentHeight,
		);
		const row = merged.effective(source);
		if (row !== source) nativeFragments.set(row, nativeFragments.get(source) ?? false);
		let layout = layoutRow(row, cursor.columnWidthPx, measurer, note);
		const keepNext = rowKeeps[index];
		const isHeader = headerRows.includes(source);
		const cantSplit =
			Boolean(row.cantSplit) || isHeader || (!!footnotes && row.heightRule === 'exact');
		const hasKeepNext = keepNext?.wholeRow || (cantSplit && keepNext?.trailsRow);
		const followingHeight = () => {
			const next = table.rows[index + 1];
			if (!next) return followingKeepHeight?.() ?? 0;
			const nextLayout = layoutRow(next, cursor.columnWidthPx, measurer, () => {});
			return Math.max(0, rowStartHeight(next, nextLayout) - (layout.borderBottomPx ?? 0));
		};
		if (!hasKeepNext) overflowingKeepColumn = undefined;
		let oversizedFloatingKeep = Boolean(table.floating && overflowingKeepColumn === cursor.column);
		if (hasKeepNext && overflowingKeepColumn !== cursor.column) {
			let chainHeight = layout.heightPx;
			let lastBorderBottom = layout.borderBottomPx ?? 0;
			for (let j = index; j < table.rows.length; j++) {
				if (
					j > index &&
					!rowKeeps[j]?.wholeRow &&
					!(table.rows[j]?.cantSplit && rowKeeps[j]?.trailsRow)
				)
					break;
				const next = table.rows[j + 1];
				if (next) {
					const nextLayout = layoutRow(next, cursor.columnWidthPx, measurer, () => {});
					// In a paginated floating table, the chain only needs to reach the start of
					// the first following row that can split and has no keep chain of its own.
					if (
						table.floating &&
						!next.cantSplit &&
						!headerRows.includes(next) &&
						!rowKeeps[j + 1]?.wholeRow
					) {
						chainHeight += Math.max(0, rowStartHeight(next, nextLayout) - lastBorderBottom);
						break;
					}
					chainHeight += nextLayout.heightPx - lastBorderBottom;
					lastBorderBottom = nextLayout.borderBottomPx ?? 0;
				} else {
					chainHeight += followingKeepHeight?.() ?? 0;
				}
			}
			const remaining = cursor.remainingHeightPx() - fragmentHeight;
			const canMove = !cursor.atColumnTop || fragmentRows.some((item) => !item.repeated);
			if (chainHeight > remaining + 1e-6) {
				// A floating table already falling back to paginated flow can start a splittable
				// keep chain here when the whole chain cannot fit in a fresh column.
				oversizedFloatingKeep = Boolean(
					table.floating && !cantSplit && chainHeight > cursor.columnHeightPx + 1e-6,
				);
				if (canMove && !oversizedFloatingKeep) {
					const previousWidth = cursor.columnWidthPx;
					startNewFragment();
					if (cursor.columnWidthPx !== previousWidth)
						layout = layoutRow(row, cursor.columnWidthPx, measurer, note);
				}
				if (chainHeight > cursor.columnHeightPx + 1e-6) overflowingKeepColumn = cursor.column;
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
	placeTable(scratch, table, measurer, () => {});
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

function rowStartHeight(source: LayoutTableRow, row: RowLayout): number {
	const first = firstRowLine(row);
	return source.cantSplit || !Number.isFinite(first)
		? row.heightPx
		: Math.max(first, row.minimumHeightPx ?? 0);
}

function firstRowLine(row: RowLayout): number {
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
