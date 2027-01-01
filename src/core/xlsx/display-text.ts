import { isCellError, type Cell, type Workbook } from './model';
import { formatValue } from './numfmt';
import { styleAt } from './styles';

/** The formatted text used by value filters and editing commands. */
export function displayText(workbook: Workbook, cell: Cell | undefined): string {
	if (!cell || cell.value === null) return '';
	const value = cell.value;
	if (isCellError(value)) return value.error;
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	if (cell.richText && typeof value === 'string') return value;
	return formatValue(value, styleAt(workbook, cell.styleId).numFmt, {
		date1904: workbook.date1904,
	}).text;
}

/** AutoFilter ignores surrounding ASCII spaces, but keeps tabs and nonbreaking spaces. */
export function trimFilterText(text: string): string {
	let start = 0;
	let end = text.length;
	while (text[start] === ' ') start++;
	while (end > start && text[end - 1] === ' ') end--;
	return text.slice(start, end);
}

/** What the value list, custom equality and the blank item match. */
export function filterText(workbook: Workbook, cell: Cell | undefined): string {
	return trimFilterText(displayText(workbook, cell));
}
