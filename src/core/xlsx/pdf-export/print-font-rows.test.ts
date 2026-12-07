// Excel sizes a row without a saved height to the largest font among its cells when it opens the
// file, and prints it scaled for its print device. Expected values are measured on Excel's native
// PDF export of the same packages.
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { staticPdfFonts } from '../../pdf/write';
import { loadXlsx } from '../read';
import { HEAD, X, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';
import { pdfGridMetrics } from './print-metrics';

/** Fonts: 0 the default (`family` at `size`), 1 Calibri 13, 2 Calibri 8, 3 Calibri 16 bold. */
const styles = (size: number, family: string) =>
	`${HEAD}<styleSheet xmlns="${X}"><fonts count="4"><font><sz val="${size}"/><name val="${family}"/></font>` +
	'<font><sz val="13"/><name val="Calibri"/></font><font><sz val="8"/><name val="Calibri"/></font>' +
	'<font><b/><sz val="16"/><name val="Calibri"/></font></fonts>' +
	'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
	'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
	'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4">' +
	[0, 1, 2, 3]
		.map((id) => `<xf numFmtId="0" fontId="${id}" fillId="0" borderId="0" xfId="0"/>`)
		.join('') +
	'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

interface Rows {
	/** The default font size and family. */
	size?: number;
	family?: string;
	/** The style of column A in every row. */
	style: number;
	/** Column A holds no value, only the style. */
	empty?: boolean;
	/** Column B takes the style of column A too. */
	both?: boolean;
	/** Attributes of every `<row>`. */
	row?: string;
	/** Elements before `<sheetData>`. */
	format?: string;
	count?: number;
}

async function workbook({
	size = 11,
	family = 'Calibri',
	style,
	empty,
	both,
	row = '',
	format = '',
	count = 80,
}: Rows) {
	const rows = Array.from({ length: count }, (_, i) => {
		const r = i + 1;
		const a = empty
			? `<c r="A${r}" s="${style}"/>`
			: `<c r="A${r}" s="${style}" t="inlineStr"><is><t>Row ${r}</t></is></c>`;
		const b = `<c r="B${r}"${both ? ` s="${style}"` : ''} t="inlineStr"><is><t>B${r}</t></is></c>`;
		return `<row r="${r}"${row}>${a}${b}</row>`;
	}).join('');
	const xml = ws(
		rows,
		`${format}<cols><col min="1" max="1" width="30" customWidth="1"/></cols>`,
		'<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	return loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: styles(size, family) }),
	);
}

const printedPoints = async (rows: Rows) => {
	const book = await workbook({ ...rows, count: 2 });
	const metrics = pdfGridMetrics(book, 0, book.sheets[0]!, staticPdfFonts({}));
	return Math.round(metrics.rowHeight(0) * 0.75 * 1000) / 1000;
};

/** The first and last `B<n>` row printed on each page. */
async function pageRows(rows: Rows) {
	const { bytes } = await exportXlsxPdf(await workbook(rows));
	const pdf = await openPdf(bytes);
	const pages: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++) {
		const numbers = (await pdf.page(index)).spans
			.map((span) => /^B(\d+)$/.exec(span.text)?.[1])
			.filter((n) => n !== undefined)
			.map(Number);
		pages.push(`${Math.min(...numbers)}-${Math.max(...numbers)}`);
	}
	return pages;
}

describe('printed rows without a saved height', () => {
	it('takes the line height of the largest font, scaled for the printer', async () => {
		expect(await printedPoints({ style: 1 })).toBe(16.68);
		expect(await printedPoints({ style: 3 })).toBe(20.28);
		expect(await printedPoints({ size: 10.5, style: 1 })).toBe(16.8);
	});

	it('scales a row of a sheet whose default font is Arial 10 as one in Calibri 11', async () => {
		expect(await printedPoints({ family: 'Arial', size: 10, style: 1 })).toBe(16.68);
		expect(await printedPoints({ family: 'Arial', size: 10, style: 2 })).toBe(12.36);
		expect(await printedPoints({ family: 'Arial', size: 10, style: 3 })).toBe(20.28);
	});

	it('sizes a row to the family of its font, not to Calibri at that size (#738)', async () => {
		// Fonts whose print device is not measured keep the screen rows Excel gives them.
		expect(await printedPoints({ family: 'Arial', size: 13, style: 0 })).toBe(16.5);
		expect(await printedPoints({ family: 'Verdana', size: 16, style: 0 })).toBe(19.5);
		expect(await printedPoints({ family: 'Segoe UI', size: 11, style: 0 })).toBe(16.5);
	});

	it('counts a formatted empty cell, as Excel does', async () => {
		expect(await printedPoints({ style: 1, empty: true })).toBe(16.68);
	});

	it('prints a row of a smaller default font at that font, not at the sheet default', async () => {
		expect(await printedPoints({ size: 10.5, style: 0 })).toBe(13.92);
		expect(await printedPoints({ size: 10.5, style: 2 })).toBe(13.92);
		expect(await printedPoints({ style: 2 })).toBe(14.52);
	});

	it('never prints a row below one line of the default font', async () => {
		expect(await printedPoints({ style: 2, both: true })).toBe(14.52);
		expect(await printedPoints({ size: 10.5, style: 2, both: true })).toBe(13.92);
	});

	it('keeps the standard row as the floor of a row', async () => {
		const format = '<sheetFormatPr defaultRowHeight="15"/>';
		expect(await printedPoints({ size: 10.5, style: 1, format })).toBe(16.8);
		expect(await printedPoints({ style: 2, both: true, format })).toBe(14.52);
		// A defaultRowHeight saved without customHeight is not the floor: Excel opens these rows of
		// Calibri 8 at the 15 pt standard row of Calibri 11, HPageBreaks(1) at row 49.
		const short = '<sheetFormatPr defaultRowHeight="12.75"/>';
		expect(await printedPoints({ style: 1, format: short })).toBe(16.68);
		expect(await printedPoints({ style: 2, both: true, format: short })).toBe(14.52);
	});

	it('prints a saved or authored height at the device ratio of the default font', async () => {
		// Excel: 20 pt rows break every 36 rows on A4 with 1 inch margins, 12.95 pt rows every 55,
		// authored 15 pt rows (Calibri 11 sheet default, Arial 10 rows) every 48.
		expect(await printedPoints({ style: 1, row: ' ht="20" customHeight="1"' })).toBe(19.32);
		expect(await printedPoints({ style: 1, row: ' ht="12.95" customHeight="1"' })).toBe(12.48);
		const arial = { family: 'Arial', size: 10, style: 0, row: ' ht="15" customHeight="1"' };
		expect(await printedPoints(arial)).toBe(14.52);
		const authored = '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>';
		expect(await printedPoints({ style: 1, format: authored })).toBe(14.52);
		// Fonts whose print device is not measured keep the authored points.
		expect(await printedPoints({ family: 'Verdana', size: 10, style: 0, format: authored })).toBe(
			15,
		);
	});

	it('prints the declared standard row of an Arial 10 sheet for the printer', async () => {
		const format = '<sheetFormatPr defaultRowHeight="12.75"/>';
		const arial = { family: 'Arial', size: 10, style: 0, format };
		expect(await printedPoints(arial)).toBe(12.36);
		// Excel: HPageBreaks(1) at row 57 on A4 with 1 inch margins (56 rows of 12.36 pt, not 54).
		expect(await pageRows(arial)).toEqual(['1-56', '57-80']);
	});

	it('breaks the pages where Excel breaks them', async () => {
		expect(await pageRows({ style: 1 })).toEqual(['1-41', '42-80']);
		expect(await pageRows({ size: 10.5, style: 2 })).toEqual(['1-50', '51-80']);
	});
});
