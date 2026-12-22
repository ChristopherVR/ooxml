/**
 * The border fields of a table cell's style, one record per edge, and the two edits every border
 * command makes with them (Borders, Draw Table, Eraser).
 */
import type { PptxTableCellStyle } from '../../core/types';
import { CELL_LINE_KEYS } from '../../core/utils/table-cell-lines';

export type TableEdgeSide = 'Top' | 'Bottom' | 'Left' | 'Right';

/** A border line as the cell model keeps it: CSS px, colour and `a:prstDash` name. */
export interface TableEdgeLine {
	width: number;
	color: string;
	dash: string;
}

export const NO_TABLE_EDGE: TableEdgeLine = { width: 0, color: 'transparent', dash: 'solid' };

const EDGE_KEYS = {
	Top: CELL_LINE_KEYS.top,
	Bottom: CELL_LINE_KEYS.bottom,
	Left: CELL_LINE_KEYS.left,
	Right: CELL_LINE_KEYS.right,
} as const satisfies Record<TableEdgeSide, unknown>;

/** `style` with `line` on one edge. */
export function withTableEdge(
	style: PptxTableCellStyle | undefined,
	side: TableEdgeSide,
	line: TableEdgeLine,
): PptxTableCellStyle {
	const keys = EDGE_KEYS[side];
	const next: PptxTableCellStyle = { ...style };
	next[keys.width] = line.width;
	next[keys.color] = line.color;
	next[keys.dash] = line.dash;
	delete next[keys.segments];
	return next;
}

/** True when the cell's own style draws that edge (a table style's lines are not counted). */
export function tableEdgeDrawn(
	style: PptxTableCellStyle | undefined,
	side: TableEdgeSide,
): boolean {
	const keys = EDGE_KEYS[side];
	const width = style?.[keys.width];
	const color = style?.[keys.color];
	return typeof width === 'number' && width > 0 && color !== undefined && color !== 'transparent';
}

export const TABLE_DIAGONAL_KEYS = {
	Down: CELL_LINE_KEYS.diagonalDown,
	Up: CELL_LINE_KEYS.diagonalUp,
} as const;
