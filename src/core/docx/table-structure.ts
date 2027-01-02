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
import {
	continuationsOf,
	mergeOrigin,
	spanOf,
	tableGrid,
	tooManyColumns,
	type GridCell,
} from './table-grid';
import { edgesOf, regridFromEdges, type PlacedCell } from './table-regrid';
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
 * Inserts `count` rows above or below row `row`, shaped like it. A cell inside a vertical merge that
 * continues through the new rows is part of that merge; any other new cell stands alone.
 */
export function insertRow(
	table: Table,
	row: number,
	where: 'above' | 'below',
	newId: IdFactory,
	count = 1,
): Table | undefined {
	const grid = tableGrid(table);
	const reference = grid?.rows[row];
	if (!grid || !reference || count < 1) return undefined;
	const at = where === 'above' ? row : row + 1;
	const next = copyTable(table);
	const added = () =>
		reference.map((entry) => {
			const cell = emptyCell(newId, entry.cell, entry.span, entry.cell.widthTwips);
			const following = grid.cellAt(at, entry.col);
			if (following?.cell.verticalMerge === 'continue' && following.span === entry.span)
				cell.verticalMerge = 'continue';
			return cell;
		});
	const properties = paddedRowProperties(table);
	next.rows.splice(at, 0, ...Array.from({ length: count }, added));
	properties.splice(at, 0, ...Array.from({ length: count }, () => copiedRowProperties(table, row)));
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

/**
 * A cell of a new column as the Insert Left and Insert Right buttons of Word 16 make it: `like`,
 * the cell it goes before (the last one at the end of a row), lends it its paragraph formatting,
 * shading, text direction and borders. Between two cells its right border is the one it shares with
 * the cell that follows.
 */
function newColumnCell(
	newId: IdFactory,
	like: TableCell,
	between: boolean,
	width: Twips,
): TableCell {
	const created: TableCell = { paragraphs: [emptyParagraph(newId, like.paragraphs[0])] };
	if (like.widthTwips !== undefined) created.widthTwips = width;
	if (like.shadingFill) created.shadingFill = like.shadingFill;
	if (like.shadingThemeFill) created.shadingThemeFill = structuredClone(like.shadingThemeFill);
	if (like.textDirection) created.textDirection = like.textDirection;
	if (like.borders) {
		const { right, ...borders } = structuredClone(like.borders);
		const shared = between ? borders.left && structuredClone(borders.left) : right;
		created.borders = { ...borders, ...(shared && { right: shared }) };
	}
	return created;
}

/** The edges of the grid columns. Without a grid each counts as one twip, and an edit adds none. */
const columnEdges = (table: Table, columns: number): number[] =>
	edgesOf(Array.from({ length: columns }, (_, index) => Math.max(1, table.grid?.[index] ?? 1)));

/**
 * Inserts `count` columns to the left or right of the cell that covers grid column `col` in row `row`,
 * as the buttons of Word 16 do (`table-column-edits`; its object model numbers the cells instead).
 * Every row gets that many cells there: at that edge of the cell, before a merged cell that the edge runs
 * through, or after the last cell of a row that ends sooner. All are as wide as the cell they go
 * before in `row`, or as its last cell, so the rows stay as long as they were among each other. The
 * grid is counted again from the cell edges.
 */
export function insertColumn(
	table: Table,
	col: number,
	where: 'left' | 'right',
	newId: IdFactory,
	row = 0,
	count = 1,
): Table | undefined {
	const grid = tableGrid(table);
	const chosen = grid?.cellAt(row, col);
	if (!grid || !chosen || count < 1) return undefined;
	const edges = columnEdges(table, grid.columns);
	const leftOf = (entry: GridCell) => edges[entry.col] ?? 0;
	const rightOf = (entry: GridCell) => edges[entry.col + entry.span] ?? leftOf(entry);
	const right = where === 'right';
	const measure = (right && grid.rows[row]?.[chosen.index + 1]) || chosen;
	const width = rightOf(measure) - leftOf(measure);
	const edge = right ? rightOf(chosen) : leftOf(chosen);
	const next = copyTable(table);
	const placed = grid.rows.map((cells, r): PlacedCell[] => {
		const found = cells.findIndex((entry) => rightOf(entry) > edge);
		const at = found < 0 ? cells.length : found;
		const following = cells[at];
		const like = following ?? cells[at - 1]!;
		next.rows[r]!.splice(
			at,
			0,
			...Array.from({ length: count }, () =>
				newColumnCell(newId, mergeOrigin(grid, like).cell, at > 0 && !!following, twips(width)),
			),
		);
		const items = cells.map((entry, index) => {
			const shift = index >= at ? width * count : 0;
			return {
				index: index + (index >= at ? count : 0),
				left: leftOf(entry) + shift,
				right: rightOf(entry) + shift,
			};
		});
		const left = following ? leftOf(following) : rightOf(like);
		items.splice(
			at,
			0,
			...Array.from({ length: count }, (_, added) => ({
				index: at + added,
				left: left + width * added,
				right: left + width * (added + 1),
			})),
		);
		return items;
	});
	if (!regridFromEdges(next, placed)) return undefined;
	const { columns } = tableGrid(next) ?? {};
	if (!columns || tooManyColumns(columns, grid.columns)) return undefined;
	if (!table.grid) delete next.grid;
	return next;
}

/**
 * Takes apart the vertical merges a re-grid moved off the cell they continue: such a continuation
 * starts a merge of its own (which ends at once unless the cells below still line up with it).
 */
export function separateMisalignedMerges(table: Table): void {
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
 * only partly in the columns goes whole, and the row's other cells keep their widths and close up
 * behind its empty columns before (`gridBefore`, which loses the deleted columns it had), so the
 * row can end short (`gridAfter`, with `wAfter`). A row left without cells goes too, and a vertical
 * merge whose cells no longer line up comes apart. Undefined when no cell would be left.
 */
export function deleteColumns(table: Table, first: number, last: number): Table | undefined {
	const grid = tableGrid(table);
	if (!grid || first < 0 || last >= grid.columns || first > last) return undefined;
	const edges = columnEdges(table, grid.columns);
	const rows = grid.rows.map((cells) =>
		cells.filter((entry) => entry.col > last || entry.col + entry.span <= first),
	);
	const next = copyTable(table);
	const properties = paddedRowProperties(next);
	const placed: PlacedCell[][] = [];
	rows.forEach((kept, r) => {
		if (!kept.length) return;
		const before = grid.rows[r]?.[0]?.col ?? 0;
		const lostEnd = Math.max(first, Math.min(before, last + 1));
		const lost = first < before ? (edges[lostEnd] ?? 0) - (edges[first] ?? 0) : 0;
		let left = (edges[before] ?? 0) - lost;
		placed.push(
			kept.map(({ col, span }, index) => {
				const right = left + (edges[col + span] ?? 0) - (edges[col] ?? 0);
				const place = { index, left, right };
				left = right;
				return place;
			}),
		);
	});
	if (!placed.length) return undefined;
	next.rows = rows
		.map((kept, r) => kept.flatMap(({ index }) => next.rows[r]?.[index] ?? []))
		.filter((cells) => cells.length);
	storeRowProperties(
		next,
		properties.filter((_, r) => rows[r]?.length),
	);
	if (!regridFromEdges(next, placed)) return undefined;
	separateMisalignedMerges(next);
	const valid = tableGrid(next);
	if (!table.grid) delete next.grid;
	return valid && next;
}
