import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { createEditSession } from '../edit/index';
import { internStyle, styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { CellViewCache } from '../ui/grid/view-cache';
import { builtinTableStyle, tableStyles } from './table-style';
import { cellView } from './cell-view';

function tableBook(styleName = 'TableStyleMedium2') {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	['Region', 'Units', 'Sales'].forEach((value, col) => putCell(sheet, 0, col, { value }));
	for (let row = 1; row <= 4; row++)
		['North', row, row * 10].forEach((value, col) => putCell(sheet, row, col, { value }));
	const session = createEditSession(workbook);
	session.createTable(0, { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } }, true, styleName);
	return { workbook, sheet, session };
}

const view = (workbook: ReturnType<typeof tableBook>['workbook'], row: number, col: number) => {
	const at = tableStyles(workbook, workbook.sheets[0]!);
	const tableStyle = at(row, col);
	return cellView(workbook, 0, row, col, undefined, tableStyle ? { tableStyle } : {});
};

describe('built-in table styles', () => {
	it('defines all 60 styles from the ECMA-376 presets', () => {
		for (const [family, count] of [
			['Light', 21],
			['Medium', 28],
			['Dark', 11],
		] as const)
			for (let index = 1; index <= count; index++)
				expect(builtinTableStyle(`TableStyle${family}${index}`), `${family}${index}`).toBeDefined();
		expect(builtinTableStyle('TableStyleMedium29')).toBeUndefined();
		expect(builtinTableStyle('Custom')).toBeUndefined();
	});

	it('moves each style of a group to its own accent', () => {
		const header = (name: string) =>
			builtinTableStyle(name)!.find((element) => element.region === 'headerRow')!.style.fill;
		expect(header('TableStyleMedium2')).toMatchObject({ fgColor: { theme: 4 } });
		expect(header('TableStyleMedium7')).toMatchObject({ fgColor: { theme: 9 } });
		const whole = (name: string) =>
			builtinTableStyle(name)!.find((element) => element.region === 'wholeTable')!.style.fill;
		expect(whole('TableStyleDark9')).toMatchObject({ fgColor: { theme: 4 } });
		expect(whole('TableStyleDark10')).toMatchObject({ fgColor: { theme: 6 } });
	});

	it('draws the header fill, white bold header text and banded rows', () => {
		const { workbook } = tableBook();
		const header = view(workbook, 0, 0);
		expect(header.fill).toEqual({ background: '#4472C4' });
		expect(header.font.bold).toBe(true);
		expect(header.font.color.toUpperCase()).toBe('#FFFFFF');
		// Accent 1 lightened by 80% (Excel shows D9E1F2; the shared tint rounds one step off).
		const band = view(workbook, 1, 1).fill;
		expect(band).toEqual({ background: expect.stringMatching(/^#D[9A]E[12]F[23]$/i) });
		expect(view(workbook, 2, 1).fill).toBeUndefined();
		expect(view(workbook, 3, 1).fill).toEqual(band);
		expect(view(workbook, 1, 1).borders.top?.color.toUpperCase()).toBe('#8EA9DB');
	});

	it('follows the table options and lets direct cell formatting win', () => {
		const { workbook, sheet } = tableBook();
		sheet.tables[0]!.showRowStripes = false;
		expect(view(workbook, 1, 1).fill).toBeUndefined();
		const red = internStyle(workbook, {
			...styleAt(workbook, 0),
			fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FF0000' } },
			font: { ...styleAt(workbook, 0).font, color: { rgb: '00B050' } },
		});
		putCell(sheet, 0, 1, { value: 'Units', styleId: red });
		const header = view(workbook, 0, 1);
		expect(header.fill).toEqual({ background: '#FF0000' });
		expect(header.font.color.toUpperCase()).toBe('#00B050');
	});

	it('paints blank table cells in the grid cache', () => {
		const { workbook, sheet } = tableBook();
		sheet.rows.get(1)!.delete(2);
		const cache = new CellViewCache({
			workbook: () => workbook,
			sheet: () => sheet,
			sheetIndex: () => 0,
			session: () => undefined,
		});
		expect(cache.get(0, 0)?.fill).toEqual({ background: '#4472C4' });
		expect(cache.get(1, 2)?.fill).toEqual(view(workbook, 1, 1).fill);
		expect(cache.get(6, 0)).toBeNull();
	});
});
