/**
 * The border fields of a table cell's style, one record per edge, and the two edits every border
 * command makes with them (Borders, Draw Table, Eraser).
 */
import type { PptxTableCellStyle } from '../../core/types';

export type TableEdgeSide = 'Top' | 'Bottom' | 'Left' | 'Right';

/** A border line as the cell model keeps it: CSS px, colour and `a:prstDash` name. */
export interface TableEdgeLine {
	width: number;
	color: string;
	dash: string;
}

export const NO_TABLE_EDGE: TableEdgeLine = { width: 0, color: 'transparent', dash: 'solid' };

const EDGE_KEYS = {
	Top: {
		width: 'borderTopWidth',
		color: 'borderTopColor',
		dash: 'borderTopDash',
		segments: 'borderTopDashSegments',
	},
	Bottom: {
		width: 'borderBottomWidth',
		color: 'borderBottomColor',
		dash: 'borderBottomDash',
		segments: 'borderBottomDashSegments',
	},
	Left: {
		width: 'borderLeftWidth',
		color: 'borderLeftColor',
		dash: 'borderLeftDash',
		segments: 'borderLeftDashSegments',
	},
	Right: {
		width: 'borderRightWidth',
		color: 'borderRightColor',
		dash: 'borderRightDash',
		segments: 'borderRightDashSegments',
	},
} as const satisfies Record<
	TableEdgeSide,
	Record<'width' | 'color' | 'dash' | 'segments', keyof PptxTableCellStyle>
>;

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
	Down: { width: 'borderDiagDownWidth', color: 'borderDiagDownColor' },
	Up: { width: 'borderDiagUpWidth', color: 'borderDiagUpColor' },
} as const satisfies Record<'Down' | 'Up', Record<'width' | 'color', keyof PptxTableCellStyle>>;
