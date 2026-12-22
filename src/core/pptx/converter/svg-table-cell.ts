import type { PptxTableCell, PptxTableCellStyle, PptxTableRow } from '../core/types/table';
import { svgAttributes as attrs } from './svg-xml';

export interface SvgCellBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

type DashSegments = PptxTableCellStyle['borderTopDashSegments'];
type DashArray = (
	dash: string | undefined,
	width: number,
	custom?: DashSegments,
) => string | undefined;

export type CellEdge = 'top' | 'bottom' | 'left' | 'right';
export const CELL_EDGES = ['top', 'bottom', 'left', 'right'] as const;
export const CELL_EDGE_KEYS = {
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
} as const;

/** A cell's style after the table style was applied to it (`withStaticTableStyles`). */
export interface StaticTableCellStyle extends PptxTableCellStyle {
	/** Edges whose line is the table style's, with the precedence of the part it comes from. */
	tableStyleEdges?: Partial<Record<CellEdge, number>> | undefined;
}

/** Whether the cell says anything about its own lines, so no default grid is drawn for it. */
export function hasSvgCellBorders(style: PptxTableCellStyle | undefined): boolean {
	return (
		style !== undefined &&
		(CELL_EDGES.some((edge) => {
			const { color, width } = CELL_EDGE_KEYS[edge];
			return style[color] !== undefined || style[width] !== undefined;
		}) ||
			[
				style.borderDiagDownColor,
				style.borderDiagDownWidth,
				style.borderDiagUpColor,
				style.borderDiagUpWidth,
			].some((value) => value !== undefined))
	);
}

interface EdgeLine {
	/** The cell the line comes from: its units are drawn as one line. */
	owner: object;
	/** Infinity for the cell's own line, else the precedence of the table style's part. */
	rank: number;
	width: number;
	color: string;
	dash: string | undefined;
	segments: DashSegments;
}

function edgeLine(style: StaticTableCellStyle, edge: CellEdge): EdgeLine | undefined {
	const keys = CELL_EDGE_KEYS[edge];
	const color = style[keys.color];
	const authored = style[keys.width];
	if (color === undefined && authored === undefined) return undefined;
	const paint = color ?? style.borderColor ?? '#CCCCCC';
	const width = authored ?? 1;
	return {
		owner: style,
		rank: style.tableStyleEdges?.[edge] ?? Infinity,
		width: width > 0 && paint !== 'none' && paint !== 'transparent' ? width : 0,
		color: paint,
		dash: style[keys.dash],
		segments: style[keys.segments],
	};
}

/** The cells of the grid a table cell covers. */
export interface CellSpan {
	row: number;
	column: number;
	rows: number;
	columns: number;
}

const clampSpan = (span: number | undefined, most: number) =>
	Math.max(1, Math.min(most, Number.isFinite(span) ? Math.floor(span ?? 1) : 1));

/**
 * The cells that are drawn and the grid each covers. A span ends at the edge of the grid and at the
 * first cell that no merge hides, whatever number the file gives, so no two cells overlap and the
 * work on all spans together is that of the grid. A span also covers cells that short rows leave
 * out, up to a number no real table reaches.
 */
export function svgTableCells(
	rows: readonly PptxTableRow[],
	columnCount: number,
): { cell: PptxTableCell; span: CellSpan }[] {
	/** By column, the first row that no cell above reaches. */
	const free: number[] = [];
	let missing = 1_000_000;
	const hidden = (row: number, column: number) => {
		const cell = rows[row]?.cells[column];
		return cell ? !!(cell.hMerge || cell.vMerge) : missing-- > 0;
	};
	return rows.flatMap(({ cells }, row) =>
		cells.flatMap((cell, column) => {
			if (cell.hMerge || cell.vMerge) return [];
			const right = column + clampSpan(cell.gridSpan, columnCount - column);
			const bottom = row + clampSpan(cell.rowSpan, rows.length - row);
			let end = column + 1;
			while (end < right && hidden(row, end) && (free[end] ?? 0) <= row) end++;
			const span = { row, column, rows: 0, columns: end - column };
			let clear = true;
			do {
				span.rows++;
				for (let at = column; at < end && clear; at++) clear = hidden(row + span.rows, at);
			} while (clear && row + span.rows < bottom);
			for (let at = column; at < end; at++) free[at] = row + span.rows;
			return [{ cell, span }];
		}),
	);
}

/**
 * The lines of a table. Two cells share every inner edge and each may name a line for it, so an
 * edge is settled once: a cell's own line beats one from the table style, then the style part of
 * higher precedence, then the wider line, then the cell the file names later. Columns count from the
 * left, also in a right-to-left table: a cell's left line is the one on its left side.
 */
export class SvgTableEdges {
	/** By row line (`across`) or column line (`down`), then by the unit along it. */
	readonly #across = new Map<number, Map<number, EdgeLine>>();
	readonly #down = new Map<number, Map<number, EdgeLine>>();

	add(span: CellSpan, style: StaticTableCellStyle): void {
		for (const edge of CELL_EDGES) {
			const line = edgeLine(style, edge);
			if (!line) continue;
			const across = edge === 'top' || edge === 'bottom';
			const at = across
				? span.row + (edge === 'bottom' ? span.rows : 0)
				: span.column + (edge === 'right' ? span.columns : 0);
			const first = across ? span.column : span.row;
			const count = across ? span.columns : span.rows;
			const lines = across ? this.#across : this.#down;
			const units = lines.get(at) ?? new Map<number, EdgeLine>();
			lines.set(at, units);
			for (let unit = first; unit < first + count; unit++) {
				const other = units.get(unit);
				if (
					!other ||
					line.rank > other.rank ||
					(line.rank === other.rank && line.width >= other.width)
				)
					units.set(unit, line);
			}
		}
	}

	/** Draws every edge. `columns` and `rows` hold the positions of the grid lines. */
	markup(columns: readonly number[], rows: readonly number[], dashArray: DashArray): string {
		const parts: string[] = [];
		const draw = (across: boolean) => {
			const [positions, along] = across ? [rows, columns] : [columns, rows];
			for (const [at, units] of across ? this.#across : this.#down) {
				const position = positions[at];
				if (position === undefined) continue;
				const sorted = [...units].sort(([first], [second]) => first - second);
				for (let index = 0; index < sorted.length;) {
					const [start, line] = sorted[index]!;
					let end = start + 1;
					index++;
					while (sorted[index]?.[0] === end && sorted[index]?.[1].owner === line.owner) {
						end++;
						index++;
					}
					const from = along[start];
					const to = along[end];
					if (!line.width || from === undefined || to === undefined) continue;
					parts.push(
						`<line${attrs({
							x1: across ? from : position,
							y1: across ? position : from,
							x2: across ? to : position,
							y2: across ? position : to,
							stroke: line.color,
							'stroke-width': line.width,
							'stroke-dasharray': dashArray(
								line.dash,
								line.width,
								line.dash === 'custom' ? line.segments : undefined,
							),
						})} />`,
					);
				}
			}
		};
		draw(true);
		draw(false);
		return parts.join('');
	}
}

/** The two diagonal lines of a cell. */
export function svgCellDiagonals(
	{ x, y, width, height }: SvgCellBox,
	style: PptxTableCellStyle,
): string {
	// A width without a colour is what a diagonal with `a:noFill` leaves in the model.
	const line = (y1: number, y2: number, stroke: string | undefined, size = 1) =>
		stroke && stroke !== 'none' && stroke !== 'transparent' && size > 0
			? `<line${attrs({ x1: x, y1, x2: x + width, y2, stroke, 'stroke-width': size })} />`
			: '';
	return (
		line(y, y + height, style.borderDiagDownColor, style.borderDiagDownWidth) +
		line(y + height, y, style.borderDiagUpColor, style.borderDiagUpWidth)
	);
}
