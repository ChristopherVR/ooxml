/** Tables and their cells. */
import type { TablePptxElement } from '../../../index';
import { setCellText } from '../../../editor/render/table-cell-edit';
import {
	MAX_SPLIT_PARTS,
	MAX_TABLE_SIDE,
	mergeTableCells,
	resizeTableCell,
	splitTableCell,
	type TableEdit,
} from '../../../editor/render/table-split';
import { tableCellAt } from '../../tools/table-cell-format';
import { invalid } from '../errors';
import { applyFont, cellStyles, restyleCell } from '../model/cell-font';
import type { FontTarget } from '../model/font';
import { cellFill } from '../model/paint';
import { findShape, shapeId } from '../model/shapes';
import type { CellModel, TableModel } from '../model/tables';
import { ClientObject } from '../runtime/client-object';
import { CountedCollection } from '../runtime/collection';
import { queueCall, queueItem } from '../runtime/calls';
import type { DeckTransaction } from '../runtime/deck-transaction';
import type { ObjectMembers } from '../runtime/object-types';
import { countValue, indexValue, textValue } from '../runtime/values';
import { Shape } from './shapes';
import { TableCellBorders, TableCellMargins } from './table-lines';
import { ShapeFill, ShapeFont, alignmentProperty } from './text';
import { anchorName, anchorValue } from './text-frame';

export class TableCell extends ClientObject {
	/** Paragraphs are separated by `\n`. */
	declare text: string;
	declare readonly rowIndex: number;
	declare readonly columnIndex: number;
	/** The rows and columns the cell spans. */
	declare readonly rowCount: number;
	declare readonly columnCount: number;
	declare horizontalAlignment: string | null;
	declare verticalAlignment: string | null;
	declare readonly borders: TableCellBorders;
	declare readonly fill: ShapeFill;
	declare readonly font: ShapeFont;
	declare readonly margins: TableCellMargins;

	static readonly members: ObjectMembers<CellModel> = {
		properties: {
			text: {
				get: ({ cell }) => cell.text,
				set: ({ element, row, column }, value) => {
					const text = textValue(value).replace(/\r\n?/gu, '\n');
					Object.assign(element, setCellText(element, row, column, text));
				},
			},
			rowIndex: { get: ({ row }) => row },
			columnIndex: { get: ({ column }) => column },
			rowCount: { get: ({ cell }) => Math.max(1, cell.rowSpan ?? 1) },
			columnCount: { get: ({ cell }) => Math.max(1, cell.gridSpan ?? 1) },
			horizontalAlignment: alignmentProperty(
				({ cell }) => {
					const fallback = cell.style?.align ?? 'left';
					const own = cell.paragraphs?.map(({ align }) => align ?? fallback) ?? [];
					return own.length > 0 ? own : [fallback];
				},
				(model, align) => restyleCell(model, { align }),
			),
			verticalAlignment: {
				get: ({ cell }) => anchorName(cell.style?.vAlign, cell.style?.anchorCtr),
				set: ({ cell }, value) => {
					const { anchor, centered } = anchorValue(value);
					cell.style = { ...cell.style, vAlign: anchor, anchorCtr: centered };
				},
			},
		},
		navigation: {
			borders: { type: () => TableCellBorders, get: (cell) => cell },
			fill: { type: () => ShapeFill, get: ({ cell }) => cellFill(cell) },
			font: {
				type: () => ShapeFont,
				get: (cell): FontTarget => ({
					styles: () => cellStyles(cell),
					apply: (updates) => applyFont(cell, updates),
				}),
			},
			margins: { type: () => TableCellMargins, get: (cell) => cell },
		},
	};

	/**
	 * Makes the cell span that many rows and columns; 1 and 1 take a merged cell apart. The text of
	 * cells it takes in is added to its own.
	 */
	resize(rowCount: number, columnCount: number): void {
		queueCall<CellModel>(
			this,
			'resize',
			[rowCount, columnCount],
			({ element, row, column }, args) =>
				changeTable(
					element,
					resizeTableCell(
						element,
						row,
						column,
						countValue(args[0], MAX_TABLE_SIDE),
						countValue(args[1], MAX_TABLE_SIDE),
					),
				),
		);
	}

	/** Splits the cell into rows and columns of the same size. The first new cell keeps the text. */
	split(rowCount: number, columnCount: number): void {
		queueCall<CellModel>(
			this,
			'split',
			[rowCount, columnCount],
			({ element, row, column }, args, transaction) =>
				changeTable(
					element,
					splitTableCell(
						element,
						row,
						column,
						countValue(args[0], MAX_SPLIT_PARTS),
						countValue(args[1], MAX_SPLIT_PARTS),
					),
					transaction,
				),
		);
	}
}

const cellCount = ({ tableData }: TablePptxElement) =>
	(tableData?.rows.length ?? 0) * (tableData?.columnWidths.length ?? 0);

/** Takes over the outcome of a table edit, or fails with its reason. */
function changeTable(
	element: TablePptxElement,
	edit: TableEdit,
	transaction?: DeckTransaction,
): void {
	if (typeof edit === 'string') throw invalid(edit);
	transaction?.countCreatedCells(cellCount(edit) - cellCount(element));
	Object.assign(element, edit);
}

/** The cell that starts at a position, or null where a merged cell covers it. */
function cellAt({ element }: TableModel, args: readonly unknown[]) {
	const { rows, columnWidths } = element.tableData;
	const row = indexValue(args[0], rows.length, 'row');
	const column = indexValue(args[1], columnWidths.length, 'column');
	const cell = rows[row]?.cells[column];
	return !cell || cell.hMerge || cell.vMerge ? null : { row, column, cell };
}

interface CellKey {
	row: number;
	column: number;
}

const findCell = ({ shape, element }: TableModel, { row, column }: CellKey): CellModel => ({
	shape,
	element,
	row,
	column,
	cell: tableCellAt(element.tableData, row, column),
});

const isMerged = ({ rowSpan, gridSpan }: CellModel['cell']) =>
	(rowSpan ?? 1) > 1 || (gridSpan ?? 1) > 1;

/** The merged cells of a table, row by row. */
export class TableCellCollection extends CountedCollection<TableCell> {
	static readonly members: ObjectMembers<TableModel> = {
		properties: {},
		collection: {
			type: () => TableCell,
			keys: ({ element }) =>
				element.tableData.rows.flatMap(({ cells }, row) =>
					cells.flatMap((cell, column) =>
						!cell.hMerge && !cell.vMerge && isMerged(cell) ? [{ row, column }] : [],
					),
				),
			find: (table, key) => findCell(table, key as CellKey),
		},
	};

	/** The merged cell that starts at a position, or a null object. */
	getItemAtOrNullObject(rowIndex: number, columnIndex: number): TableCell {
		return queueItem<TableModel, CellKey, TableCell>(
			this,
			TableCell,
			'getItemAtOrNullObject',
			[rowIndex, columnIndex],
			{
				pick: (table, args) => {
					const found = cellAt(table, args);
					return found && isMerged(found.cell) ? { row: found.row, column: found.column } : null;
				},
				find: findCell,
				orNull: true,
			},
		);
	}
}

export class Table extends ClientObject {
	declare readonly rowCount: number;
	declare readonly columnCount: number;
	/** The text of every cell, by row. */
	declare readonly values: readonly (readonly string[])[];

	static readonly members: ObjectMembers<TableModel> = {
		properties: {
			rowCount: { get: ({ element }) => element.tableData.rows.length },
			columnCount: { get: ({ element }) => element.tableData.columnWidths.length },
			values: {
				get: ({ element }, transaction) => {
					const { rows } = element.tableData;
					transaction.countValue(rows.reduce((cells, row) => cells + row.cells.length, 0));
					return rows.map((row) => row.cells.map((cell) => cell.text));
				},
			},
		},
	};

	/** A cell, or a null object for a position a merged cell covers. */
	getCellOrNullObject(rowIndex: number, columnIndex: number): TableCell {
		return queueItem<TableModel, CellKey, TableCell>(
			this,
			TableCell,
			'getCellOrNullObject',
			[rowIndex, columnIndex],
			{
				pick: (table, args) => {
					const found = cellAt(table, args);
					return found && { row: found.row, column: found.column };
				},
				find: findCell,
				orNull: true,
			},
		);
	}

	/** The cells that span more than one row or column. */
	getMergedAreas(): TableCellCollection {
		return queueItem<TableModel, true, TableCellCollection>(
			this,
			TableCellCollection,
			'getMergedAreas',
			[],
			{ pick: () => true, find: (table) => table },
		);
	}

	/** Makes one cell of an area. It keeps the text of every cell, one paragraph after another. */
	mergeCells(rowIndex: number, columnIndex: number, rowCount: number, columnCount: number): void {
		queueCall<TableModel>(
			this,
			'mergeCells',
			[rowIndex, columnIndex, rowCount, columnCount],
			({ element }, args) => {
				const { rows, columnWidths } = element.tableData;
				changeTable(
					element,
					mergeTableCells(
						element,
						indexValue(args[0], rows.length, 'row'),
						indexValue(args[1], columnWidths.length, 'column'),
						countValue(args[2], MAX_TABLE_SIDE),
						countValue(args[3], MAX_TABLE_SIDE),
					),
				);
			},
		);
	}

	getShape(): Shape {
		return queueItem<TableModel, string, Shape>(this, Shape, 'getShape', [], {
			pick: ({ shape }) => shapeId(shape),
			find: ({ shape }, id) => findShape(shape.owner, id),
		});
	}
}

/** The values passed to `addTable`, as text for each cell. */
export function tableValues(values: unknown, rows: number, columns: number): string[][] {
	const cellText = (row: number, column: number) => {
		if (values === undefined) return '';
		const line: unknown = Array.isArray(values) ? values[row] : undefined;
		if (!Array.isArray(values) || values.length !== rows || !Array.isArray(line))
			throw invalid(`"values" must have ${rows} rows`);
		if (line.length !== columns) throw invalid(`Each row of "values" must have ${columns} cells`);
		return textValue(line[column]);
	};
	return Array.from({ length: rows }, (_row, row) =>
		Array.from({ length: columns }, (_column, column) => cellText(row, column)),
	);
}
