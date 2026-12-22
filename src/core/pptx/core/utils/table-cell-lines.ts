/** Where a table cell's style keeps its lines, and which side of the next cell shares each one. */
import type { PptxTableCellStyle } from '../types';

export type CellSide = 'top' | 'bottom' | 'left' | 'right';
export type CellBorderEdge = CellSide | 'diagonalDown' | 'diagonalUp';

/** The style properties that hold one line; a diagonal has no dash in the cell model. */
export type CellLineKeys = Record<'width' | 'color', keyof PptxTableCellStyle> &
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
} as const satisfies Record<CellBorderEdge, CellLineKeys>;

/** The side of the neighbouring cell on the same grid line. Both cells carry the line. */
export const CELL_SIDE_ACROSS = {
	top: 'bottom',
	bottom: 'top',
	left: 'right',
	right: 'left',
} as const satisfies Record<CellSide, CellSide>;
