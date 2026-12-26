/**
 * A pasted table as a table of the model: its rows fit one grid of Word's size without holes,
 * its columns have the widths that the source gives, and what a table style gave it where it was
 * copied becomes its own formatting in a document that does not have the style.
 */
import { htmlTableGrid } from '../../text/html-table-grid';
import { MAX_TABLE_COLUMNS } from '../table-grid';
import type { ContentControl } from '../content-control-model';
import { withCellSpacing } from '../cell-spacing';
import type { Table } from '../model';
import type { TableCell, TableStyleCatalog } from '../table-model';
import { twips } from '../units';
import type { ClipboardCell, ClipboardRow, ClipboardTable } from './table-data';

/** One cell as pasted; `content` is whatever the caller keeps there. */
export interface PastedCell<T> {
	data: ClipboardCell;
	colSpan: number;
	/** Rows down; clipped to those there are. */
	rowSpan: number;
	contentControl?: ContentControl | undefined;
	content: readonly T[];
}

export interface PastedRow<T> {
	data: ClipboardRow;
	cells: readonly PastedCell<T>[];
}

export interface PastedTable<T> {
	table: Table;
	/** The pasted cell each cell of the model came from; none for those that fill up a row. */
	sources: Map<TableCell, PastedCell<T>>;
	/** Whether it has no merged cells and no columns left out. */
	plain: boolean;
}

type RowProperties = NonNullable<Table['rowProperties']>[number];
type Item<T> = PastedCell<T> & { gap?: true };

/**
 * The rows of a pasted table as Word can hold them. What goes past its last column joins the last
 * cell there; spans that then still do not fit are dropped, never what the cells hold.
 */
function placedRows<T>(source: readonly PastedRow<T>[]) {
	const rows = source.map(({ data: { gridBefore }, cells }): Item<T>[] => {
		const items = cells.map((cell) => ({ ...cell }));
		const extra = items.splice(MAX_TABLE_COLUMNS);
		const last = items.at(-1);
		if (last && extra.length)
			last.content = [...last.content, ...extra.flatMap(({ content }) => content)];
		return gridBefore && items.length + gridBefore <= MAX_TABLE_COLUMNS
			? [{ content: [], data: {}, colSpan: gridBefore, rowSpan: 1, gap: true }, ...items]
			: items;
	});
	const place = () =>
		htmlTableGrid(
			rows,
			() => 0,
			(item) => item,
			MAX_TABLE_COLUMNS,
		);
	let placed = place();
	if (!placed || isHuge(placed)) {
		for (const item of rows.flat()) Object.assign(item, { colSpan: 1, rowSpan: 1 });
		placed = place()!;
	}
	// Rows without any cell still get one.
	return { ...placed, columns: Math.max(1, placed.columns) };
}

/**
 * More places than a sheet that people paste has. Empty rows cost a page nothing, but every place
 * in them would become a cell of its own, to go on a merge or to fill the row.
 */
const isHuge = ({ rows, columns }: { rows: readonly unknown[]; columns: number }): boolean =>
	rows.length * columns > 250_000;

/** The widths of the columns, from what the source gives; not `known` when it leaves some open. */
function columnWidths<T>(
	{ columns, rows }: ReturnType<typeof placedRows<T>>,
	{ grid, widthTwips }: ClipboardTable,
): { widths: number[]; known: boolean } {
	const widths = grid?.length === columns ? [...grid] : new Array<number>(columns).fill(0);
	const cells = rows.flat().filter(({ cell }) => !cell.gap);
	// The narrow cells first: what they say decides how the wider ones divide.
	for (const { cell, column, colSpan } of cells.sort((a, b) => a.colSpan - b.colSpan)) {
		const { widthPercent = 0 } = cell.data;
		const width = cell.data.widthTwips ?? widthPercent * (widthTwips ?? 0);
		const own = Array.from({ length: colSpan }, (_, at) => column + at);
		const open = own.filter((each) => !widths[each]);
		const left = width - own.reduce((sum, each) => sum + widths[each]!, 0);
		if (left > 0) for (const each of open) widths[each] = left / open.length;
	}
	const open = widths.filter((width) => !width).length;
	const total = widths.reduce((sum, width) => sum + width, 0);
	const rest = Math.max(((widthTwips ?? TEXT_WIDTH) - total) / (open || 1), 360);
	return {
		widths: widths.map((width) => Math.max(1, Math.round(width || rest))),
		known: !open,
	};
}
/** 6.5 inches, the text of a letter page: what columns share that the source says nothing of. */
const TEXT_WIDTH = 9360;

/** The formatting a cell has in a document without the style of its table. */
function withoutStyle({ styled, ...own }: ClipboardCell): ClipboardCell {
	if (!styled) return own;
	const borders = { ...styled.borders, ...own.borders };
	const margins = { ...styled.margins, ...own.margins };
	return {
		...own,
		...(!own.verticalAlign && styled.verticalAlign && { verticalAlign: styled.verticalAlign }),
		...(!own.shadingFill && styled.shadingFill && { shadingFill: styled.shadingFill }),
		...(Object.keys(borders).length && { borders }),
		...(Object.keys(margins).length && { margins }),
	};
}

/** A merge from above that goes on: how wide it is and how many rows it still takes. */
interface Rest {
	colSpan: number;
	left: number;
}

/** The cells of a row of the model, with continuations of the merges above and no holes. */
function rowCells<T>(
	placed: ReturnType<typeof placedRows<T>>,
	index: number,
	rests: (Rest | undefined)[],
	sources: Map<TableCell, PastedCell<T>>,
	keepShort: boolean,
): { cells: TableCell[]; before: number; after: number } {
	const starts = new Map(placed.rows[index]!.map((item) => [item.column, item]));
	const cells: TableCell[] = [];
	let before = 0;
	let after = 0;
	for (let column = 0; column < placed.columns;) {
		const start = starts.get(column);
		const above = rests[column];
		const span = start?.colSpan ?? above?.colSpan ?? 1;
		if (start?.cell.gap) before = span;
		else if (start) {
			after = 0;
			const cell: TableCell = { paragraphs: [], ...(start.cell.data as Partial<TableCell>) };
			if (span > 1) cell.gridSpan = span;
			if (start.rowSpan > 1) {
				cell.verticalMerge = 'restart';
				rests[column] = { colSpan: span, left: start.rowSpan - 1 };
			}
			if (start.cell.contentControl) cell.contentControl = start.cell.contentControl;
			sources.set(cell, start.cell);
			cells.push(cell);
		} else if (above) {
			const cell: TableCell = { paragraphs: [], verticalMerge: 'continue' };
			if (span > 1) cell.gridSpan = span;
			if (--above.left === 0) rests[column] = undefined;
			cells.push(cell);
			after = 0;
		} else {
			// A short row of a page ends in empty cells, as in Word.
			after++;
			cells.push({ paragraphs: [] });
		}
		column += span;
	}
	// Columns that the source says the row leaves out; a row must have one cell to stand in a file.
	after = keepShort ? Math.min(after, cells.length - 1) : 0;
	return { cells: after ? cells.slice(0, -after) : cells, before, after };
}
/** The table that `data` and `source` say; `id` is new in the document. */
export function pastedTable<T>(
	id: string,
	data: ClipboardTable,
	source: readonly PastedRow<T>[],
	tableStyles?: TableStyleCatalog,
): PastedTable<T> {
	const known = data.style !== undefined && Object.hasOwn(tableStyles?.styles ?? {}, data.style);
	/** Its style is not here: what it gave becomes the table's own. */
	const lost = data.style !== undefined && !known;
	const placed = placedRows(source);
	const sources = new Map<TableCell, PastedCell<T>>();
	const { style, look, cellSpacing, grid: _grid, styled: shown, ...own } = data;
	const { widths, known: sized } = columnWidths(placed, data);
	const rests: (Rest | undefined)[] = [];
	const rowProperties: RowProperties[] = [];
	let plain = true;
	const rows = source.map((row, index) => {
		const { gridBefore: _before, gridAfter, ...format } = row.data;
		const { cells, before, after } = rowCells(
			placed,
			index,
			rests,
			sources,
			Boolean(gridAfter) || isHuge(placed),
		);
		plain &&= !before && !after && cells.every((cell) => !cell.gridSpan && !cell.verticalMerge);
		rowProperties.push({
			...(format as RowProperties),
			...(before && { gridBefore: before }),
			...(after && { gridAfter: after }),
		});
		let column = before;
		for (const cell of cells) {
			const span = cell.gridSpan ?? 1;
			const width = widths.slice(column, column + span).reduce((sum, each) => sum + each, 0);
			if (sized && !cell.widthPercent) cell.widthTwips ??= twips(width);
			column += span;
			const item = sources.get(cell);
			if (item && lost) Object.assign(cell, withoutStyle(item.data));
			delete (cell as ClipboardCell).styled;
		}
		return cells;
	});
	const looks = lost
		? { ...shown, ...own, cellMargins: { ...shown?.cellMargins, ...own.cellMargins } }
		: own;
	const table: Table = {
		type: 'table',
		id,
		...(looks as Partial<Table>),
		...(known && { style: style!, ...(look && { look }) }),
		// Columns of unknown width are as wide as what is in them.
		...(!sized && { layout: 'autofit' as const }),
		grid: widths.map((width) => twips(width)),
		rows,
		rowProperties,
	};
	return {
		table:
			cellSpacing === undefined
				? table
				: withCellSpacing(table, cellSpacing === 'nil' ? 'none' : twips(cellSpacing)),
		sources,
		plain,
	};
}
