/** Tables and their cells. */
import type { CellBorderEdge, PptxTableCell, TextStyle } from '../../../index';
import { CELL_LINE_KEYS } from '../../../index';
import {
	applyTableCellsTextStyle,
	type TableCellTextStyleUpdate,
} from '../../../editor/render/table-cells-text-style';
import { setCellText } from '../../../editor/render/table-cell-edit';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import {
	CELL_MARGIN_KEYS,
	setCellBorder,
	setCellMargin,
	tableCellAt,
	type CellBorderInput,
	type CellMarginSide,
} from '../../tools/table-cell-format';
import { invalid, unsupported } from '../errors';
import type { FontTarget } from '../model/font';
import { DASH_STYLES, cellFill, shownColor } from '../model/paint';
import { findShape, shapeId, tableElement, type ShapeModel } from '../model/shapes';
import { ClientObject } from '../runtime/client-object';
import { queueItem } from '../runtime/calls';
import type { NavigationMember, ObjectMembers, PropertyMember } from '../runtime/object-types';
import { colorValue, indexValue, numberValue, textValue } from '../runtime/values';
import { Shape } from './shapes';
import { ShapeFill, ShapeFont, alignmentProperty } from './text';
import { anchorName, anchorValue } from './text-frame';

export interface TableModel {
	shape: ShapeModel;
	element: ReturnType<typeof tableElement>;
}

interface CellModel extends TableModel {
	row: number;
	column: number;
	cell: PptxTableCell;
}

interface BorderModel extends CellModel {
	edge: CellBorderEdge;
}

const border = (model: BorderModel, line: CellBorderInput) =>
	setCellBorder(model.element.tableData, model.row, model.column, model.edge, line);

const lineOf = ({ cell, edge }: BorderModel) => {
	const keys: { width: string; color: string; dash?: string } = CELL_LINE_KEYS[edge];
	const style = (cell.style ?? {}) as Record<string, string | number | undefined>;
	return {
		width: style[keys.width] as number | undefined,
		color: style[keys.color] as string | undefined,
		dash: keys.dash === undefined ? undefined : (style[keys.dash] as string | undefined),
	};
};

/** One line of a cell. A property is null while the table style, not the cell, decides it. */
export class TableCellBorder extends ClientObject {
	declare color: string | null;
	/** A `ShapeLineDashStyle`. Diagonal lines are solid. */
	declare dashStyle: string | null;
	/** Points. */
	declare weight: number | null;

	static readonly members: ObjectMembers<BorderModel> = {
		properties: {
			color: {
				get: (model) => {
					const { color } = lineOf(model);
					return color === undefined ? null : shownColor(color);
				},
				set: (model, value) => border(model, { color: colorValue(value) }),
			},
			dashStyle: {
				get: (model) => {
					const { dash, color } = lineOf(model);
					return dash === undefined
						? color === undefined
							? null
							: 'Solid'
						: DASH_STYLES.name(dash);
				},
				set: (model, value) => border(model, { dash: DASH_STYLES.stored(value) }),
			},
			weight: {
				get: (model) => {
					const { width } = lineOf(model);
					return width === undefined ? null : pixelsToPoints(width);
				},
				set: (model, value) => {
					const weight = numberValue(value, 0, 1584);
					border(model, weight === 0 ? { none: true } : { weight });
				},
			},
		},
	};
}

const edge = (name: CellBorderEdge): NavigationMember<CellModel> => ({
	type: () => TableCellBorder,
	get: (model): BorderModel => ({ ...model, edge: name }),
});

export class TableCellBorders extends ClientObject {
	declare readonly bottom: TableCellBorder;
	declare readonly diagonalDown: TableCellBorder;
	declare readonly diagonalUp: TableCellBorder;
	declare readonly left: TableCellBorder;
	declare readonly right: TableCellBorder;
	declare readonly top: TableCellBorder;

	static readonly members: ObjectMembers<CellModel> = {
		properties: {},
		navigation: {
			bottom: edge('bottom'),
			diagonalDown: edge('diagonalDown'),
			diagonalUp: edge('diagonalUp'),
			left: edge('left'),
			right: edge('right'),
			top: edge('top'),
		},
	};
}

/** A cell margin in points. The defaults are those of `a:tcPr` (0.1 and 0.05 inch). */
const margin = (side: CellMarginSide, fallback: number): PropertyMember<CellModel> => ({
	get: ({ cell }) => {
		const pixels = cell.style?.[CELL_MARGIN_KEYS[side]];
		return pixels === undefined ? fallback : pixelsToPoints(pixels);
	},
	set: ({ element, row, column }, value) =>
		setCellMargin(element.tableData, row, column, side, numberValue(value, 0, 4000)),
});

export class TableCellMargins extends ClientObject {
	/** Points. */
	declare bottom: number;
	declare left: number;
	declare right: number;
	declare top: number;

	static readonly members: ObjectMembers<CellModel> = {
		properties: {
			bottom: margin('bottom', 3.6),
			left: margin('left', 7.2),
			right: margin('right', 7.2),
			top: margin('top', 3.6),
		},
	};
}

/** The run formatting of a cell in `TextStyle` units; cells keep their sizes in points. */
function cellStyles({ cell }: CellModel): TextStyle[] {
	const base = {
		bold: cell.style?.bold,
		italic: cell.style?.italic,
		underline: cell.style?.underline,
		color: cell.style?.color,
		fontFamily: cell.style?.fontFamily,
		fontSize: cell.style?.fontSize,
	};
	const runs = (cell.textRuns ?? []).filter((run) => !run.isParagraphBreak && !run.isLineBreak);
	return (runs.length > 0 ? runs : [{}]).map((run) => {
		const own = Object.fromEntries(Object.entries(run).filter(([, value]) => value !== undefined));
		const { fontSize, ...style } = { ...base, ...own } as TextStyle;
		return {
			...style,
			...(fontSize !== undefined && { fontSize: pointsToPixels(fontSize) }),
		};
	});
}

function restyleCell({ element, row, column }: CellModel, update: TableCellTextStyleUpdate): void {
	Object.assign(element, applyTableCellsTextStyle(element, [{ row, col: column }], update));
}

function applyFont(model: CellModel, updates: Partial<TextStyle>): void {
	const { fontSize, underlineStyle, bold, italic, underline, strikethrough, color, fontFamily } =
		updates;
	if (underlineStyle !== undefined && underlineStyle !== 'sng')
		throw unsupported('Table text has a single underline or none in this object model');
	const update: TableCellTextStyleUpdate = {
		...(bold !== undefined && { bold }),
		...(italic !== undefined && { italic }),
		...(underline !== undefined && { underline }),
		...(strikethrough !== undefined && { strikethrough }),
		...(color !== undefined && { color }),
		...(fontFamily !== undefined && { fontFamily }),
		...(fontSize !== undefined && { fontSize: pixelsToPoints(fontSize) }),
	};
	restyleCell(model, update);
}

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
		return queueItem<TableModel, { row: number; column: number }, TableCell>(
			this,
			TableCell,
			'getCellOrNullObject',
			[rowIndex, columnIndex],
			{
				pick: ({ element }, args) => {
					const { rows, columnWidths } = element.tableData;
					const row = indexValue(args[0], rows.length, 'row');
					const column = indexValue(args[1], columnWidths.length, 'column');
					const cell = rows[row]?.cells[column];
					return !cell || cell.hMerge || cell.vMerge ? null : { row, column };
				},
				find: ({ shape, element }, { row, column }): CellModel => ({
					shape,
					element,
					row,
					column,
					cell: tableCellAt(element.tableData, row, column),
				}),
				orNull: true,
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
