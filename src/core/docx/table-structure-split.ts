// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Split Cells on a table with merged cells. Results follow Word's
// (src/core/docx/__fixtures__/word-table-structure.json): a cell of one grid column split into
// several adds grid columns, one that spans columns and is split into another number of cells gets
// even cells and a grid rebuilt from every row's cell edges, and a vertical merge comes apart into
// a divisor of its rows.
import type { Table, TableCell } from './model';
import {
	continuationsOf,
	MAX_TABLE_COLUMNS,
	rowSpanOf,
	tableGrid,
	tooManyColumns,
	type GridCell,
	type TableGrid,
} from './table-grid';
import { edgesOf, regridFromEdges, type PlacedCell } from './table-regrid';
import {
	copiedRowProperties,
	copyTable,
	emptyCell,
	paddedRowProperties,
	storeRowProperties,
	type IdFactory,
} from './table-structure-cells';
import { normalizeMerges } from './table-structure';
import { hasRowGaps, settleRowGaps, widenRowGap } from './table-structure-gaps';
import { twips, type Twips } from './units';

export interface SplitCellOptions {
	/** Writer keeps a cell's paragraphs together even across a column split. */
	readonly keepParagraphsInFirstCell?: boolean;
}

/** A new cell edge this close to an existing one (0.01 inch) takes its place. */
const EDGE_SNAP_TWIPS = 15;

/** `total` dealt out over `parts`, as evenly as whole numbers allow, the first taking one more. */
function distribute(total: number, parts: number): number[] {
	const base = Math.floor(total / parts);
	const rest = total % parts;
	return Array.from({ length: parts }, (_, i) => base + (i < rest ? 1 : 0));
}

/** Even widths of `parts` cells over `total` twips; the last one takes what is left over. */
const evenWidths = (total: number, parts: number): Twips[] => {
	const each = Math.floor(total / parts);
	return Array.from({ length: parts }, (_, i) =>
		twips(i === parts - 1 ? total - each * (parts - 1) : each),
	);
};

const sum = (values: readonly number[]): number =>
	values.reduce((total, value) => total + value, 0);

/** Where each new cell goes: its grid columns and its width, when the table has any. */
interface Part {
	span: number;
	width: Twips | undefined;
}

/**
 * Splits the cell at `row`, `index` into `columns` side-by-side cells and `rows` stacked ones.
 * The text stays in the first cell, except that a column split deals the paragraphs out. A cell
 * split into rows makes the other cells of its row vertical merges that run through the new rows.
 * A vertical merge splits into a number of rows that divides its height, as in Word ("The number
 * must be a divisor of 3"); any other count is refused.
 */
export function splitCell(
	table: Table,
	row: number,
	index: number,
	rows: number,
	columns: number,
	newId: IdFactory,
	options?: SplitCellOptions,
): Table | undefined {
	const grid = tableGrid(table);
	const origin = grid?.rows[row]?.[index];
	if (!grid || !origin || origin.cell.verticalMerge === 'continue') return undefined;
	if (![rows, columns].every((n) => Number.isInteger(n) && n >= 1 && n <= MAX_TABLE_COLUMNS))
		return undefined;
	if (rows === 1 && columns === 1) return undefined;
	const height = rowSpanOf(grid, origin);
	if (height > 1 && height % rows !== 0) return undefined;
	const members = [origin, ...continuationsOf(grid, origin)];
	const next = copyTable(table);
	const regrid = columns > 1 && origin.span > 1 && columns !== origin.span;
	if (columns > 1) {
		const parts = regrid
			? evenParts(table, origin, columns)
			: columnParts(table, next, grid, origin, members, columns);
		if (!parts) return undefined;
		placeParts(next, origin, members, parts, newId, options);
		if (regrid && !regridAround(next, table, grid, origin, members, parts)) return undefined;
	}
	if (hasRowGaps(next) && !settleRowGaps(next)) return undefined;
	if (rows > 1) {
		if (height === 1) stackRows(next, origin, rows, columns, newId);
		else uncouple(next, members, height / rows, columns);
	}
	normalizeMerges(next);
	const split = tableGrid(next);
	return split && !tooManyColumns(split.columns, grid.columns) ? next : undefined;
}

/** The parts of a split that keeps the grid's lines, adding columns to a cell of one column. */
function columnParts(
	table: Table,
	next: Table,
	grid: TableGrid,
	origin: GridCell,
	members: readonly GridCell[],
	columns: number,
): Part[] | undefined {
	const own = (table.grid ?? []).slice(origin.col, origin.col + origin.span);
	if (columns === origin.span)
		return own.length
			? own.map((width) => ({ span: 1, width }))
			: Array.from({ length: columns }, () => ({ span: 1, width: undefined }));
	const total = own.length ? sum(own) : (origin.cell.widthTwips ?? 0);
	if (next.grid && total < columns) return undefined;
	const widths = evenWidths(total, columns);
	if (next.grid) next.grid.splice(origin.col, 1, ...widths);
	// Other rows: any cell over the split column grows to keep covering it.
	grid.rows.forEach((cells, r) => {
		if (members.some((m) => m.row === r)) return;
		const over = cells.find((e) => e.col <= origin.col && origin.col < e.col + e.span);
		const cell = over && next.rows[r]?.[over.index];
		if (cell) cell.gridSpan = (cell.gridSpan ?? 1) + columns - 1;
		else for (let k = 1; k < columns; k++) widenRowGap(next, r, origin.col);
	});
	return widths.map((width) => ({ span: 1, width: total > 0 ? width : undefined }));
}

/** Even parts of a cell over several grid columns; an edge beside an existing one takes its place. */
function evenParts(table: Table, origin: GridCell, columns: number): Part[] | undefined {
	if (!table.grid) return undefined;
	const lines = edgesOf(table.grid.map(Number));
	const left = lines[origin.col] ?? 0;
	const right = lines[origin.col + origin.span] ?? left;
	if (right - left < columns * EDGE_SNAP_TWIPS * 2) return undefined;
	const inner = lines.slice(origin.col + 1, origin.col + origin.span);
	const cuts = [left];
	for (const width of evenWidths(right - left, columns).slice(0, -1)) {
		const even = left + width * cuts.length;
		cuts.push(inner.find((line) => Math.abs(line - even) < EDGE_SNAP_TWIPS) ?? even);
	}
	cuts.push(right);
	return cuts.slice(1).map((edge, i) => ({ span: 1, width: twips(edge - (cuts[i] ?? 0)) }));
}

/** Rebuilds the grid from the cell edges of every row, with the split cell's rows as `parts`. */
function regridAround(
	next: Table,
	table: Table,
	grid: TableGrid,
	origin: GridCell,
	members: readonly GridCell[],
	parts: readonly Part[],
): boolean {
	const lines = edgesOf((table.grid ?? []).map(Number));
	const placed = grid.rows.map((cells, r) => {
		const split = members.find((member) => member.row === r);
		const row: PlacedCell[] = [];
		for (const entry of cells) {
			let left = lines[entry.col] ?? 0;
			if (entry !== split) {
				row.push({ index: row.length, left, right: lines[entry.col + entry.span] ?? left });
				continue;
			}
			for (const part of parts) {
				const right = left + (part.width ?? 0);
				row.push({ index: row.length, left, right });
				left = right;
			}
		}
		return row;
	});
	return Boolean(regridFromEdges(next, placed, [lines.at(-1) ?? 0]));
}

/** Replaces every member of the split cell by its parts (a vertical merge stays one in each). */
function placeParts(
	next: Table,
	origin: GridCell,
	members: readonly GridCell[],
	parts: readonly Part[],
	newId: IdFactory,
	options: SplitCellOptions | undefined,
): void {
	for (const member of members) {
		const target = next.rows[member.row];
		const cell = target?.[member.index];
		if (!target || !cell) continue;
		const cells: TableCell[] = parts.map(({ span, width }, i) => {
			if (i === 0) return cell;
			const part = emptyCell(newId, cell, span, width);
			if (cell.verticalMerge) part.verticalMerge = cell.verticalMerge;
			return part;
		});
		// Word 16 deals a cell's paragraphs out over the new columns of its first row, as evenly as
		// they go and the first cells taking one more (four into three: 2, 1, 1); a split into rows
		// alone leaves them all in the first cell.
		const own = member === origin ? [...cell.paragraphs] : [];
		if (!options?.keepParagraphsInFirstCell && own.length > 1) {
			let from = 0;
			distribute(own.length, cells.length).forEach((count, i) => {
				const mine = own.slice(from, from + count);
				from += count;
				const part = cells[i];
				if (part && mine.length) part.paragraphs = mine;
			});
		}
		const [first] = parts;
		if (first && first.span > 1) cell.gridSpan = first.span;
		else delete cell.gridSpan;
		if (first?.width !== undefined && cell.widthTwips !== undefined) cell.widthTwips = first.width;
		target.splice(member.index, 1, ...cells);
	}
}

/** Takes a vertical merge of `columns` cells apart into merges of `size` rows each. */
function uncouple(next: Table, members: readonly GridCell[], size: number, columns: number): void {
	members.forEach((member, k) => {
		if (k % size !== 0) return;
		for (let i = 0; i < columns; i++) {
			const cell = next.rows[member.row]?.[member.index + i];
			if (!cell) continue;
			if (size > 1) cell.verticalMerge = 'restart';
			else delete cell.verticalMerge;
		}
	});
}

/** Adds `rows - 1` rows after the split cell's row and ties the other cells to them. */
function stackRows(
	next: Table,
	origin: GridCell,
	rows: number,
	columns: number,
	newId: IdFactory,
): void {
	const source = next.rows[origin.row] ?? [];
	const splitStart = origin.index;
	const properties = paddedRowProperties(next);
	for (let step = 1; step < rows; step++) {
		const added = source.map((cell, i) => {
			const own = i >= splitStart && i < splitStart + columns;
			const copy = emptyCell(newId, cell, cell.gridSpan ?? 1, cell.widthTwips);
			if (!own) copy.verticalMerge = 'continue';
			return copy;
		});
		next.rows.splice(origin.row + step, 0, added);
		properties.splice(origin.row + step, 0, copiedRowProperties(next, origin.row));
	}
	source.forEach((cell, i) => {
		if (i >= splitStart && i < splitStart + columns) return;
		if (!cell.verticalMerge) cell.verticalMerge = 'restart';
	});
	storeRowProperties(next, properties);
}
