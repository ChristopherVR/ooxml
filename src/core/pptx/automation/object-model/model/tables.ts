/** A table and a cell of it, as the calls on them see it. */
import type { PptxTableCell } from '../../../index';
import type { tableElement, ShapeModel } from './shapes';

export interface TableModel {
	shape: ShapeModel;
	element: ReturnType<typeof tableElement>;
}

export interface CellModel extends TableModel {
	row: number;
	column: number;
	cell: PptxTableCell;
}
