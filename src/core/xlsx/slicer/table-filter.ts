import { displayText } from '../display-text';
import { getCell } from '../cells';
import {
	compileAutoFilter,
	filterUnjudged,
	rowMatchesFilter,
	setRowFiltered,
} from '../filter-rows';
import type { Table, TableColumnFilter, Workbook, Worksheet } from '../model';
import { escapeAttr } from '../write/xml-out';
import { tableAutoFilter, tableFilterBounds } from './table-filter-range';

export { tableAutoFilter, tableFilterBounds };

/** Whether a data row passes every value-list filter of the table. */
export function tableRowVisible(
	workbook: Workbook,
	sheet: Worksheet,
	table: Table,
	row: number,
): boolean {
	const filter = tableAutoFilter(table);
	return !filter || rowMatchesFilter(workbook, sheet, row, filter);
}

/** Shows or hides the table's data rows to match its column filters. */
export function applyTableFilter(workbook: Workbook, sheet: Worksheet, table: Table): void {
	if (!table.headerRow) return;
	const bounds = tableFilterBounds(table);
	const filter = tableAutoFilter(table);
	const matches = filter && compileAutoFilter(workbook, sheet, filter);
	for (let row = bounds.start.row + 1; row <= bounds.end.row; row++) {
		const visible = !matches || matches(row);
		setRowFiltered(sheet, row, !visible, !!filter);
	}
}

/**
 * Loaded rows carry one combined hidden bit: mark the rows a table filter hides so a later
 * slicer click restores them without un-hiding rows the user hid by hand.
 */
export function readTableFilteredRows(workbook: Workbook): void {
	for (const sheet of workbook.sheets)
		for (const table of sheet.tables) {
			const filter = tableAutoFilter(table);
			if (!filter) continue;
			for (let row = filter.range.start.row + 1; row <= filter.range.end.row; row++) {
				const info = sheet.rowInfo.get(row);
				if (info?.hidden && info.filteredOut === undefined)
					info.filteredOut =
						filterUnjudged(filter) || !rowMatchesFilter(workbook, sheet, row, filter);
			}
		}
}

/** The display texts of a table column's data rows, in row order (`''` for blanks). */
export function tableColumnTexts(
	workbook: Workbook,
	sheet: Worksheet,
	table: Table,
	offset: number,
) {
	const bounds = tableFilterBounds(table);
	const texts: { row: number; text: string }[] = [];
	for (let row = bounds.start.row + 1; row <= bounds.end.row; row++)
		texts.push({
			row,
			text: displayText(workbook, getCell(sheet, row, bounds.start.col + offset)),
		});
	return texts;
}

/** `<filterColumn>` for a value-list filter, as Excel writes it. */
export function filterColumnXml(offset: number, filter: TableColumnFilter): string {
	const values = filter.values.map((value) => `<filter val="${escapeAttr(value)}"/>`).join('');
	return `<filterColumn colId="${offset}"><filters${filter.blank ? ' blank="1"' : ''}>${values}</filters></filterColumn>`;
}
