// Table rows with their properties, as the content control code repeats and groups them.
import type { Table, TableCell } from '../model';
import type { TableRowProperties } from '../table-model';
import { chainOf } from './chains';

export interface Row {
	cells: TableCell[];
	props: TableRowProperties | undefined;
}

export const rowChain = (row: Row) => chainOf(row.props);
export const asTable = (rows: readonly Row[]): Table => ({
	type: 'table',
	id: '',
	rows: rows.map((row) => row.cells),
	rowProperties: rows.map((row) => row.props ?? {}),
});
export const fromTable = (table: Table): Row[] =>
	table.rows.map((cells, index) => ({ cells, props: table.rowProperties?.[index] }));
