// The mark of a spilled value, apart from the code that spills (which needs the formula values).
import type { CellAddress } from '../address';
import type { Cell } from '../model';

/** A cell whose value was written by a spilling formula anchored at `spillAnchor`. */
export interface SpilledCell extends Cell {
	/** The formula cell that owns this value (same sheet). */
	spillAnchor: CellAddress;
}

/**
 * Whether a cell's value is a dynamic-array spill result rather than user data. Writers should
 * not persist such values as constants (the anchor's formula recreates them); a spilled cell may
 * still carry its own style.
 */
export const isSpilledCell = (cell: Cell | undefined): cell is SpilledCell =>
	cell !== undefined && 'spillAnchor' in cell;

/** The anchor of a spilled cell, if it is one. */
export const spillAnchorOf = (cell: Cell | undefined): CellAddress | undefined =>
	isSpilledCell(cell) ? { ...cell.spillAnchor } : undefined;
