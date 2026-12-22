/**
 * The border fields of a table cell's style, one record per edge, and the two edits every border
 * command makes with them (Borders, Draw Table, Eraser).
 */
import type { PptxTableCellStyle } from '../../core/types';
import { CELL_LINE_KEYS, type CellSide } from '../../core/utils/table-cell-lines';

/** A border line as the cell model keeps it: CSS px, colour and `a:prstDash` name. */
export interface TableEdgeLine {
	width: number;
	color: string;
	dash: string;
}

export const NO_TABLE_EDGE: TableEdgeLine = { width: 0, color: 'transparent', dash: 'solid' };

/** `style` with `line` on one edge. */
export function withTableEdge(
	style: PptxTableCellStyle | undefined,
	side: CellSide,
	line: TableEdgeLine,
): PptxTableCellStyle {
	const keys = CELL_LINE_KEYS[side];
	const next: PptxTableCellStyle = { ...style };
	next[keys.width] = line.width;
	next[keys.color] = line.color;
	next[keys.dash] = line.dash;
	delete next[keys.segments];
	return next;
}

/** True when the cell's own style draws that edge (a table style's lines are not counted). */
export function tableEdgeDrawn(style: PptxTableCellStyle | undefined, side: CellSide): boolean {
	const keys = CELL_LINE_KEYS[side];
	const width = style?.[keys.width];
	const color = style?.[keys.color];
	return typeof width === 'number' && width > 0 && color !== undefined && color !== 'transparent';
}
