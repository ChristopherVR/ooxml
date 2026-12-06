// Excel prints a column at its screen pixels times the ratio of the default font's digit width on
// its print device to the screen one. Expected pages are Excel's VPageBreaks for the same sheets:
// A4, 50 columns, a 460 pt wide printable line (left margin 1.1289 in, right 0.75 in).
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadXlsx } from '../read';
import { DEFAULT_STYLES, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

const ROW = Array.from({ length: 50 }, (_, i) => {
	const ref = i < 26 ? String.fromCharCode(65 + i) : `A${String.fromCharCode(39 + i)}`;
	return `<c r="${ref}1"><v>${i + 1}</v></c>`;
}).join('');

/** The last column number printed on each page. */
async function pageColumns(family: string, size: number, rowHeight: number, cols = '', base = 8) {
	const xml = ws(
		`<row r="1">${ROW}</row>`,
		`<sheetFormatPr baseColWidth="${base}" defaultRowHeight="${rowHeight}"/>${cols}`,
		'<pageMargins left="1.1289" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const styles = DEFAULT_STYLES.replace(
		'<sz val="11"/><name val="Calibri"/>',
		`<sz val="${size}"/><name val="${family}"/>`,
	);
	const book = await loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles }));
	const pdf = await openPdf((await exportXlsxPdf(book)).bytes);
	const last: number[] = [];
	for (let index = 0; index < pdf.pageCount; index++) {
		const numbers = (await pdf.page(index)).spans.map(({ text }) => Number(text));
		last.push(Math.max(...numbers.filter(Number.isFinite)));
	}
	return last;
}

describe('printed column widths', () => {
	it('prints Arial 10 columns at the digit width of the print device', async () => {
		// Excel: VPageBreaks at columns 10, 19, 28, ... (9 default columns of 50.6 pt per page).
		expect((await pageColumns('Arial', 10, 12.75)).slice(0, 3)).toEqual([9, 18, 27]);
		// Excel: VPageBreaks at columns 7, 13, 19, ... (6 columns of width 12.140625 per page).
		const wide = '<cols><col min="1" max="50" width="12.140625" customWidth="1"/></cols>';
		expect((await pageColumns('Arial', 10, 12.75, wide)).slice(0, 3)).toEqual([6, 12, 18]);
	});

	it('prints other fonts at the hinted digit width of the print device', async () => {
		// Excel's VPageBreaks for 50 columns of one width: Calibri 10, 105 px columns print 75.6 pt,
		// 6 a page; Arial 8, 76 px, 8 a page; Calibri 9, 85 px, 7 a page; Calibri 16, 156 px, 4 a page.
		const cols = (width: number) =>
			`<cols><col min="1" max="50" width="${width}" customWidth="1"/></cols>`;
		expect((await pageColumns('Calibri', 10, 12.75, cols(15))).slice(0, 3)).toEqual([6, 12, 18]);
		expect((await pageColumns('Arial', 8, 11.25, cols(12.75))).slice(0, 3)).toEqual([8, 16, 24]);
		expect((await pageColumns('Calibri', 9, 12, cols(14.25))).slice(0, 3)).toEqual([7, 14, 21]);
		expect((await pageColumns('Calibri', 16, 21, cols(14.2))).slice(0, 3)).toEqual([4, 8, 12]);
	});

	it('keeps the rounded up digit width of Calibri 11', async () => {
		// Excel: VPageBreaks at columns 9, 17, 25, ... (8 default columns per page).
		expect((await pageColumns('Calibri', 11, 15)).slice(0, 3)).toEqual([8, 16, 24]);
	});

	it('widens the default columns to the base width of a sheet without a default width', async () => {
		// Excel: baseColWidth 10, 20 and 5 make 80, 152 and 40 px default columns, VPageBreaks at
		// columns 8, 15, ... and 4, 7, ... and 15, 29, ...
		expect((await pageColumns('Calibri', 11, 15, '', 10)).slice(0, 3)).toEqual([7, 14, 21]);
		expect((await pageColumns('Calibri', 11, 15, '', 20)).slice(0, 3)).toEqual([3, 6, 9]);
		expect((await pageColumns('Calibri', 11, 15, '', 5)).slice(0, 3)).toEqual([14, 28, 42]);
		// Excel: baseColWidth 13 in Arial 10 makes 96 px columns, VPageBreaks at columns 7, 13, ...
		expect((await pageColumns('Arial', 10, 12.75, '', 13)).slice(0, 3)).toEqual([6, 12, 18]);
		// Excel reads baseColWidth="0" as the default: 64 px columns, as with no baseColWidth.
		expect((await pageColumns('Calibri', 11, 15, '', 0)).slice(0, 3)).toEqual([8, 16, 24]);
	});
});
