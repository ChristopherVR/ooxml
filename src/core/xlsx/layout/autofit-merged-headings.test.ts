import { expect, it } from 'vitest';
import { putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { autoFitColumnWidth } from './autofit';
import { columnWidthToPixels } from './units';

it('skips wide merged headings while measuring ordinary cells in worksheet order', () => {
	const book = createWorkbook();
	const sheet = book.sheets[0]!;
	putCell(sheet, 9, 0, { value: 'Delivered' });
	putCell(sheet, 1, 0, { value: 'This longer title spans several columns and rows' });
	putCell(sheet, 7, 0, { value: 'This longer title spans several columns' });
	putCell(sheet, 2, 0, { value: 'The second row of a heading stays excluded' });
	putCell(sheet, 5, 0, { value: 'Pending' });
	putCell(sheet, 0, 0, { value: 'Status' });
	sheet.merges.push(
		{ start: { row: 7, col: 0 }, end: { row: 7, col: 2 } },
		{ start: { row: 4, col: 0 }, end: { row: 5, col: 0 } },
		{ start: { row: 9, col: 1 }, end: { row: 9, col: 2 } },
		{ start: { row: 1, col: 0 }, end: { row: 2, col: 2 } },
	);
	const measured: string[] = [];
	const width = autoFitColumnWidth(sheet, book, 0, (text) => {
		measured.push(text);
		return text.length * 10;
	});
	expect(measured).toEqual(['Delivered', 'Pending', 'Status']);
	expect(columnWidthToPixels(width)).toBe(96);
});
