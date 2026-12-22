import type { PptxTableCellStyle, PptxTableData, TablePptxElement } from '../../index';
import type { ToolContext, ToolResult } from '../types';
import { validateSlideIndex } from './helpers';
import { pointsToPixels } from './point-units';

export type CellBorderEdge = 'top' | 'bottom' | 'left' | 'right' | 'diagonalDown' | 'diagonalUp';
export type CellMarginSide = 'top' | 'bottom' | 'left' | 'right';

/** One line of a cell. What is left out is kept. */
export interface CellBorderInput {
	/** `#RRGGBB`. */
	color?: string | undefined;
	/** Points. */
	weight?: number | undefined;
	/** An `a:prstDash` value. Diagonal lines have none in the cell model. */
	dash?: string | undefined;
	/** True removes the line; nothing else applies then. */
	none?: boolean | undefined;
}

type LineKeys = Record<'width' | 'color', keyof PptxTableCellStyle> &
	Partial<Record<'dash' | 'segments', keyof PptxTableCellStyle>>;

export const CELL_LINE_KEYS = {
	top: {
		width: 'borderTopWidth',
		color: 'borderTopColor',
		dash: 'borderTopDash',
		segments: 'borderTopDashSegments',
	},
	bottom: {
		width: 'borderBottomWidth',
		color: 'borderBottomColor',
		dash: 'borderBottomDash',
		segments: 'borderBottomDashSegments',
	},
	left: {
		width: 'borderLeftWidth',
		color: 'borderLeftColor',
		dash: 'borderLeftDash',
		segments: 'borderLeftDashSegments',
	},
	right: {
		width: 'borderRightWidth',
		color: 'borderRightColor',
		dash: 'borderRightDash',
		segments: 'borderRightDashSegments',
	},
	diagonalDown: { width: 'borderDiagDownWidth', color: 'borderDiagDownColor' },
	diagonalUp: { width: 'borderDiagUpWidth', color: 'borderDiagUpColor' },
} as const satisfies Record<CellBorderEdge, LineKeys>;

export const CELL_MARGIN_KEYS = {
	top: 'marginTop',
	bottom: 'marginBottom',
	left: 'marginLeft',
	right: 'marginRight',
} as const satisfies Record<CellMarginSide, keyof PptxTableCellStyle>;

const ACROSS = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' } as const;
type SideEdge = keyof typeof ACROSS;

const isSide = (edge: CellBorderEdge): edge is SideEdge => edge in ACROSS;

/** The cell's text and formatting, or the reason there is no such cell. */
export function tableCellAt(data: PptxTableData, row: number, col: number) {
	const cells = data.rows[row]?.cells;
	if (!cells) throw new Error(`Row ${row} out of range (table has ${data.rows.length} rows).`);
	const cell = cells[col];
	if (!cell) throw new Error(`Column ${col} out of range (row has ${cells.length} cells).`);
	if (cell.hMerge || cell.vMerge)
		throw new Error(
			`Cell (${row}, ${col}) is covered by a merged cell: edit the cell it starts in.`,
		);
	return cell;
}

function applyLine(style: PptxTableCellStyle, edge: CellBorderEdge, line: CellBorderInput): void {
	const keys: LineKeys = CELL_LINE_KEYS[edge];
	const set = (key: keyof PptxTableCellStyle | undefined, value: unknown) => {
		if (key) (style as Record<string, unknown>)[key] = value;
	};
	if (line.none) {
		// A diagonal goes with its two values; an edge has to say it has no line, or the
		// table style's would show.
		const side = isSide(edge);
		set(keys.width, side ? 0 : undefined);
		set(keys.color, side ? 'transparent' : undefined);
		set(keys.dash, 'solid');
		set(keys.segments, undefined);
		return;
	}
	if (line.weight !== undefined) set(keys.width, pointsToPixels(line.weight));
	if (line.color !== undefined) set(keys.color, line.color);
	if (line.dash !== undefined) {
		if (!keys.dash) throw new Error('A diagonal cell border has no dash style.');
		set(keys.dash, line.dash);
		set(keys.segments, undefined);
	}
}

/** The cells across `edge` of a cell (one per grid row or column it spans). */
function neighbours(data: PptxTableData, row: number, col: number, edge: SideEdge) {
	const cell = data.rows[row]?.cells[col];
	const rows = Math.max(1, cell?.rowSpan ?? 1);
	const cols = Math.max(1, cell?.gridSpan ?? 1);
	const at =
		edge === 'top' || edge === 'bottom'
			? Array.from({ length: cols }, (_, i) => [edge === 'top' ? row - 1 : row + rows, col + i])
			: Array.from({ length: rows }, (_, i) => [row + i, edge === 'left' ? col - 1 : col + cols]);
	return at.flatMap(([r, c]) => {
		const across = data.rows[r]?.cells[c];
		return across ? [across] : [];
	});
}

/**
 * Sets one line of a cell. An outside edge is written on the cells across it too, so the two that
 * share a grid line agree, as Table Design > Borders does.
 */
export function setCellBorder(
	data: PptxTableData,
	row: number,
	col: number,
	edge: CellBorderEdge,
	line: CellBorderInput,
): void {
	const cell = tableCellAt(data, row, col);
	applyLine((cell.style ??= {}), edge, line);
	if (!isSide(edge)) return;
	for (const across of neighbours(data, row, col, edge))
		applyLine((across.style ??= {}), ACROSS[edge], line);
}

/** Sets a cell margin in points; null returns it to the default. */
export function setCellMargin(
	data: PptxTableData,
	row: number,
	col: number,
	side: CellMarginSide,
	points: number | null,
): void {
	const cell = tableCellAt(data, row, col);
	const style = (cell.style ??= {});
	style[CELL_MARGIN_KEYS[side]] = points === null ? undefined : pointsToPixels(points);
}

export interface FormatTableCellsParams {
	slideIndex: number;
	elementId: string;
	cells?: Array<{ row: number; col: number }> | undefined;
	borders?: Partial<Record<CellBorderEdge, CellBorderInput>> | undefined;
	margins?: Partial<Record<CellMarginSide, number | null>> | undefined;
}

export function formatTableCells(
	ctx: ToolContext,
	params: FormatTableCellsParams,
): ToolResult<{ formattedCount: number }> {
	const err = validateSlideIndex(params.slideIndex, ctx.pptxData.slides.length);
	if (err) throw new Error(err);
	const borders = Object.entries(params.borders ?? {}) as [CellBorderEdge, CellBorderInput][];
	const margins = Object.entries(params.margins ?? {}) as [CellMarginSide, number | null][];
	if (borders.length + margins.length === 0) throw new Error('Give borders or margins to set.');
	const element = ctx.pptxData.slides[params.slideIndex]?.elements.find(
		(candidate) => candidate.id === params.elementId,
	);
	if (element?.type !== 'table')
		throw new Error(
			element
				? `Element '${params.elementId}' is not a table.`
				: `Element '${params.elementId}' not found on slide ${params.slideIndex}.`,
		);
	const data = (element as TablePptxElement).tableData;
	if (!data) throw new Error(`Table '${params.elementId}' has no tableData.`);
	const cells =
		params.cells ??
		data.rows.flatMap((row, r) =>
			row.cells.flatMap((cell, c) => (cell.hMerge || cell.vMerge ? [] : [{ row: r, col: c }])),
		);
	// Every cell is checked before the first one changes.
	for (const { row, col } of cells) tableCellAt(data, row, col);
	for (const { row, col } of cells) {
		for (const [edge, line] of borders) setCellBorder(data, row, col, edge, line);
		for (const [side, points] of margins) setCellMargin(data, row, col, side, points);
	}
	return { pptxData: ctx.pptxData, dirty: true, result: { formattedCount: cells.length } };
}
