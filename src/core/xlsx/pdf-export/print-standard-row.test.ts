// Excel computes a sheet's standard row when it opens the file: one line of the tallest font among
// the formats of its columns, a column without one taking the default font. A `defaultRowHeight`
// saved without `customHeight` does not change it. Expected rows per page are Excel 16's
// HPageBreaks for the same sheets: A4 portrait, 1 in top and bottom margins, 300 rows.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadXlsx } from '../read';
import { loadXlsb } from '../xlsb/read';
import { HEAD, X, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

interface Sheet {
	/** The default font. */
	family: string;
	size: number;
	defaultRowHeight: number;
	/** The first and last column (1-based) formatted in Arial at `columnSize`. */
	columns?: [number, number];
	columnSize?: number;
}

/** The last row number printed on the first page. */
async function firstPageRows({ family, size, defaultRowHeight, columns, columnSize = 8 }: Sheet) {
	const rows = Array.from(
		{ length: 300 },
		(_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c></row>`,
	).join('');
	const cols = columns
		? `<cols><col min="${columns[0]}" max="${columns[1]}" width="9.140625" style="1" customWidth="1"/></cols>`
		: '';
	const xml = ws(
		rows,
		`<sheetFormatPr baseColWidth="8" defaultRowHeight="${defaultRowHeight}"/>${cols}`,
		'<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const styles =
		`${HEAD}<styleSheet xmlns="${X}"><fonts count="2"><font><sz val="${size}"/><name val="${family}"/></font>` +
		`<font><sz val="${columnSize}"/><name val="Arial"/></font></fonts>` +
		'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
		'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
		'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
		'<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
		'<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
		'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
	const book = await loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles }));
	const pdf = await openPdf((await exportXlsxPdf(book)).bytes);
	const numbers = (await pdf.page(0)).spans.map(({ text }) => Number(text));
	return Math.max(...numbers.filter(Number.isFinite));
}

describe('the standard row of a sheet without a custom default height', () => {
	it('follows the default font, not the saved defaultRowHeight', async () => {
		// Excel: 12.75 pt Arial 10 rows, HPageBreaks(1) at row 57, and 15 pt Calibri 11 rows at 49.
		for (const defaultRowHeight of [10, 13.2, 20])
			expect(await firstPageRows({ family: 'Arial', size: 10, defaultRowHeight })).toBe(56);
		for (const defaultRowHeight of [13.2, 20])
			expect(await firstPageRows({ family: 'Calibri', size: 11, defaultRowHeight })).toBe(48);
	});

	it('takes the tallest font among the formats of the columns', async () => {
		// Excel: Arial 14 columns make 18 pt rows, HPageBreaks(1) at row 41, whether every column or
		// only some take the format; Arial 8 columns 1 to 10 leave the 12.75 pt rows of Arial 10.
		const arial = { family: 'Arial', size: 10, columnSize: 14 };
		expect(await firstPageRows({ ...arial, defaultRowHeight: 20, columns: [1, 16384] })).toBe(40);
		expect(await firstPageRows({ ...arial, defaultRowHeight: 15, columns: [20, 16384] })).toBe(40);
		expect(
			await firstPageRows({ ...arial, defaultRowHeight: 20, columns: [1, 10], columnSize: 8 }),
		).toBe(56);
	});
});

describe('the default row height of a sheet saved as set by hand', () => {
	it('keeps the saved height of the rows of an Excel-saved XLSB', async () => {
		// Calibri 11, every row set to 30 pt, Letter with 1 in top and bottom margins, text in A1, A2,
		// A21, A22, A23, A65 and A66: Excel prints 21 rows a page, 30 pt apart, row 22 on page 2 and
		// A66 on page 4. At the device ratio of the font (29.04 pt) row 22 would fit on page 1.
		const book = await loadXlsb(
			readFileSync(new URL('../__fixtures__/xlsb/standard-row-30.xlsb', import.meta.url)),
		);
		expect(book.sheets[0]!.format?.customHeight).toBe(true);
		const pdf = await openPdf((await exportXlsxPdf(book)).bytes);
		const pages: string[] = [];
		for (let index = 0; index < pdf.pageCount; index++)
			pages.push((await pdf.page(index)).spans.map(({ text }) => text).join(' '));
		expect(pages).toEqual(['A1 A2 A21', 'A22 A23', '', 'A65 A66']);
	});
});
