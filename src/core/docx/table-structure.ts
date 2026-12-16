// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Row and column edits on tables with merged cells (`gridSpan`, `vMerge`). Each edit takes the
// table model and returns a new one, or undefined when the table cannot take the edit (not
// rectangular on its grid, or the edit would leave no table). The results follow what Word
// produces for the same edit; src/core/docx/__fixtures__/word-table-structure.json records them
// and table-structure.test.ts checks every one.
import type { Table, TableCell } from './model';
import {
	copiedRowProperties,
	copyTable,
	emptyCell,
	emptyParagraph,
	paddedRowProperties,
	storeRowProperties,
	type IdFactory,
} from './table-structure-cells';
import { continuationsOf, spanOf, tableGrid, type GridCell, type TableGrid } from './table-grid';
import { edgesOf, regridFromEdges, type PlacedCell } from './table-regrid';
import { hasRowGaps, settleRowGaps, widenRowGap } from './table-structure-gaps';
import { twips, type Twips } from './units';

/** Removes a vertical merge that no longer spans two rows. */
export function normalizeMerges(table: Table): void {
	table.rows.forEach((row, r) =>
		row.forEach((cell, index) => {
			if (cell.verticalMerge !== 'restart') return;
			const grid = tableGrid(table);
			const entry = grid?.rows[r]?.[index];
			if (grid && entry && !continuationsOf(grid, entry).length) delete cell.verticalMerge;
		}),
	);
}

/**
 * Inserts a row above or below row `row`, shaped like it. A cell inside a vertical merge that
 * continues through the new row is part of that merge; any other new cell stands alone.
 */
export function insertRow(
	table: Table,
	row: number,
	where: 'above' | 'below',
	newId: IdFactory,
): Table | undefined {
	const grid = tableGrid(table);
	const reference = grid?.rows[row];
	if (!grid || !reference) return undefined;
	const at = where === 'above' ? row : row + 1;
	const next = copyTable(table);
	const added = reference.map((entry) => {
		const cell = emptyCell(newId, entry.cell, entry.span, entry.cell.widthTwips);
		const following = grid.cellAt(at, entry.col);
		if (following?.cell.verticalMerge === 'continue' && following.span === entry.span)
			cell.verticalMerge = 'continue';
		return cell;
	});
	const properties = paddedRowProperties(table);
	next.rows.splice(at, 0, added);
	properties.splice(at, 0, copiedRowProperties(table, row));
	storeRowProperties(next, properties);
	return next;
}

/**
 * Deletes row `row`. A vertical merge that started in it starts in the next row instead; one
 * left with a single row becomes an ordinary cell.
 */
export function deleteRow(table: Table, row: number): Table | undefined {
	const grid = tableGrid(table);
	const cells = grid?.rows[row];
	if (!grid || !cells || table.rows.length < 2) return undefined;
	const next = copyTable(table);
	for (const entry of cells) {
		if (entry.cell.verticalMerge !== 'restart') continue;
		const [first] = continuationsOf(grid, entry);
		const promoted = first && next.rows[first.row]?.[first.index];
		if (promoted) promoted.verticalMerge = 'restart';
	}
	const properties = paddedRowProperties(table);
	next.rows.splice(row, 1);
	properties.splice(row, 1);
	storeRowProperties(next, properties);
	normalizeMerges(next);
	return next;
}

const widthOf = (table: Table, col: number): Twips | undefined => table.grid?.[col];

/**
 * A cell of a new column, placed at `at` in a row whose cells are `cells`, as Word 16 makes it:
 * the paragraph formatting of the cell that follows it (of the cell before it at the right edge),
 * and, only at an edge of the table, the shading of the edge cell; nothing else of either.
 */
function newColumnCell(
	newId: IdFactory,
	cells: readonly GridCell[],
	at: number,
	anchor: TableCell,
	width: Twips | undefined,
): TableCell {
	const following = cells[at]?.cell;
	const created: TableCell = {
		paragraphs: [emptyParagraph(newId, (following ?? anchor).paragraphs[0])],
	};
	if (anchor.widthTwips !== undefined && width !== undefined) created.widthTwips = width;
	if (at === 0 || at === cells.length) {
		if (anchor.shadingFill) created.shadingFill = anchor.shadingFill;
		if (anchor.shadingThemeFill)
			created.shadingThemeFill = structuredClone(anchor.shadingThemeFill);
	}
	return created;
}

/**
 * Inserts a column to the left or right of grid column `col`, as Word does: every row gets a new
 * one-column cell beside the cell that holds `col`, and the new grid column takes `col`'s width
 * (the table grows; no other width changes). Beside a merged cell that reaches past `col`, a row
 * gets its new cell after the merged cell, so the new column is not straight there. A column
 * inserted to the left of, or through, a merged cell follows `insertColumnBeforeMerged`. An edit
 * that would leave a vertical merge unaligned is refused.
 */
export function insertColumn(
	table: Table,
	col: number,
	where: 'left' | 'right',
	newId: IdFactory,
): Table | undefined {
	const grid = tableGrid(table);
	if (!grid || col < 0 || col >= grid.columns) return undefined;
	if (where === 'left') {
		const anchors = grid.rows.map((_, r) => grid.cellAt(r, col));
		if (anchors.some((anchor) => anchor && (anchor.col !== col || anchor.span > 1)))
			return insertColumnBeforeMerged(table, grid, col, newId);
	}
	const next = copyTable(table);
	const width = widthOf(table, col);
	const gaps = hasRowGaps(table);
	for (let r = 0; r < grid.rows.length; r++) {
		const anchor = grid.cellAt(r, col);
		const target = next.rows[r];
		if (!target) return undefined;
		// A row that leaves the column empty keeps it empty: its gap grows by the new column.
		if (!anchor) {
			widenRowGap(next, r, col);
			continue;
		}
		const at = anchor.index + (where === 'right' ? 1 : 0);
		target.splice(at, 0, newColumnCell(newId, grid.rows[r] ?? [], at, anchor.cell, width));
	}
	if (next.grid && width !== undefined)
		next.grid.splice(col + (where === 'right' ? 1 : 0), 0, width);
	if (gaps && !settleRowGaps(next)) return undefined;
	return tableGrid(next) ? next : undefined;
}

/**
 * A column inserted to the left of grid column `col` where a merged cell covers it, as Word 16
 * makes it (checked through COM, `word-table-structure.json`): the column starts where the
 * leftmost cell holding `col` starts; each row gets one new cell before its first cell that starts
 * there or later, as wide as that cell (as wide as the merged cell in its row), and the grid is
 * rebuilt from the cell edges, so the rows that grew less end short (`gridAfter`, `wAfter`). A
 * vertical merge whose cells no longer line up comes apart. Refused when a row leaves `col` empty
 * or has no cell to put the new one before.
 */
function insertColumnBeforeMerged(
	table: Table,
	grid: TableGrid,
	col: number,
	newId: IdFactory,
): Table | undefined {
	const widths = table.grid?.map(Number);
	if (!widths?.length) return undefined;
	const edges = edgesOf(widths);
	let start = col;
	for (let r = 0; r < grid.rows.length; r++) {
		const anchor = grid.cellAt(r, col);
		if (!anchor) return undefined;
		start = Math.min(start, anchor.col);
	}
	const next = copyTable(table);
	const placed: PlacedCell[][] = [];
	for (let r = 0; r < grid.rows.length; r++) {
		const cells = grid.rows[r] ?? [];
		const at = cells.findIndex((entry) => entry.col >= start);
		const following = cells[at];
		const target = next.rows[r];
		if (!following || !target) return undefined;
		const left = edges[following.col] ?? 0;
		const width = (edges[following.col + following.span] ?? left) - left;
		target.splice(at, 0, newColumnCell(newId, cells, at, following.cell, twips(width)));
		const row: PlacedCell[] = cells.map((entry, index) => {
			const shift = index >= at ? width : 0;
			return {
				index: index + (index >= at ? 1 : 0),
				left: (edges[entry.col] ?? 0) + shift,
				right: (edges[entry.col + entry.span] ?? 0) + shift,
			};
		});
		row.splice(at, 0, { index: at, left, right: left + width });
		placed.push(row);
	}
	if (!regridFromEdges(next, placed)) return undefined;
	separateMisalignedMerges(next);
	return tableGrid(next) ? next : undefined;
}

/**
 * Takes apart the vertical merges a re-grid moved off the cell they continue: such a continuation
 * starts a merge of its own (which ends at once unless the cells below still line up with it).
 */
function separateMisalignedMerges(table: Table): void {
	const places = table.rows.map((cells, r) => {
		let col = table.rowProperties?.[r]?.gridBefore ?? 0;
		return cells.map((cell) => {
			const place = { col, span: spanOf(cell) };
			col += place.span;
			return place;
		});
	});
	table.rows.forEach((cells, r) =>
		cells.forEach((cell, index) => {
			if (cell.verticalMerge !== 'continue') return;
			const own = places[r]?.[index];
			const above = places[r - 1]?.findIndex(
				(place) => place.col === own?.col && place.span === own?.span,
			);
			if (above === undefined || above < 0 || !table.rows[r - 1]?.[above]?.verticalMerge)
				cell.verticalMerge = 'restart';
		}),
	);
	normalizeMerges(table);
}

/**
 * Deletes grid columns `first` to `last`, with every cell in them, as Word 16 does: a merged cell
 * only partly in the columns goes whole, the row's other cells close up behind its empty columns
 * before (`gridBefore`, which loses the deleted columns it had) and the row ends short
 * (`gridAfter`, with `wAfter`). Deleting every column, or every cell of a row, is refused.
 */
export function deleteColumns(table: Table, first: number, last: number): Table | undefined {
	const grid = tableGrid(table);
	if (!grid || first < 0 || last >= grid.columns || first > last) return undefined;
	if (last - first + 1 >= grid.columns) return undefined;
	const next = copyTable(table);
	let partial = hasRowGaps(table);
	const properties = paddedRowProperties(next);
	for (let r = 0; r < grid.rows.length; r++) {
		const cells = grid.rows[r] ?? [];
		const inside = cells.filter(
			(entry) => entry.col <= last && entry.col + entry.span - 1 >= first,
		);
		if (inside.some((entry) => entry.col < first || entry.col + entry.span - 1 > last))
			partial = true;
		const kept = new Set(inside.map((entry) => entry.index));
		const target = next.rows[r];
		const entry = properties[r];
		if (!target || !entry) return undefined;
		next.rows[r] = target.filter((_, index) => !kept.has(index));
		const before = entry.gridBefore ?? 0;
		const lost = Math.max(0, Math.min(before - 1, last) - first + 1);
		if (lost) entry.gridBefore = before - lost;
	}
	storeRowProperties(next, properties);
	if (next.grid) next.grid.splice(first, last - first + 1);
	if (partial && !settleRowGaps(next)) return undefined;
	normalizeMerges(next);
	return tableGrid(next) ? next : undefined;
}
