// Excel prints a number that does not fit its cell with `#` across the cell, and first drops
// decimals of a General number. These cells print with the PDF standard font, whose digits are
// wider than Calibri's, so a column holds fewer characters than in Excel; `fitGeneral` has the
// texts Excel prints at each width.
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { Alignment, CellValue } from '../model';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

interface Case {
	value: CellValue;
	/** Column width in characters, as Excel's UI shows it. */
	width: number;
	numFmt?: string;
	alignment?: Alignment;
	/** Row height in points. */
	height?: number;
}

/** The text each case prints, one case per row of column A. */
async function printed(cases: Case[], locale?: string): Promise<string[]> {
	const book = createWorkbook();
	const edit = createEditSession(book);
	cases.forEach(({ value, width, numFmt, alignment, height }, row) => {
		// Each case has its own column, so its width does not limit the other cases.
		edit.setCellValue(0, row, row, value);
		const range = [parseRange(`${String.fromCharCode(65 + row)}${row + 1}`)!];
		if (numFmt) edit.applyStyle(0, range, { numFmt });
		if (alignment) edit.applyStyle(0, range, { alignment });
		// The file width adds the 5 pixel cell padding to the characters the UI shows.
		edit.setColumnWidth(0, [row], width + 5 / 7);
		if (height) edit.setRowHeight(0, [row], height);
	});
	const { bytes } = await exportXlsxPdf(book, { now: new Date(0), ...(locale && { locale }) });
	const page = await (await openPdf(bytes)).page(0);
	const spans = page.spans.map(({ text }) => text.trim()).filter(Boolean);
	expect(spans).toHaveLength(cases.length);
	return spans;
}

describe('numbers that do not fit their printed cell', () => {
	it('drops decimals of a General number to fit the column', async () => {
		expect(
			await printed([
				{ value: 48.06425, width: 6 },
				{ value: 48.06425, width: 8 },
				{ value: -0.178402, width: 8 },
				{ value: 1234.5678901, width: 5 },
				{ value: 0.000012345, width: 6 },
			]),
		).toEqual(['48.06', '48.0643', '-0.1784', '1235', '1E-05']);
	});

	it('uses the decimal separator of the locale for a fitted General number', async () => {
		expect(await printed([{ value: 48.06425, width: 6 }], 'de-DE')).toEqual(['48,06']);
	});

	it('shows # across the cell when a General number cannot fit', async () => {
		const [text] = await printed([{ value: 123456789012, width: 4 }]);
		expect(text).toMatch(/^#+$/u);
	});

	it('shows # across the cell for other numbers, dates and errors, never for text', async () => {
		const texts = await printed([
			{ value: 1234.567, width: 6, numFmt: '0.00' },
			{ value: 1234.567, width: 8, numFmt: '0.00' },
			{ value: 44501, width: 6, numFmt: 'mm/dd/yyyy' },
			{ value: { error: '#N/A' }, width: 2 },
			{ value: 'long text value', width: 3 },
		]);
		expect(texts[0]).toMatch(/^#+$/u);
		expect(texts[1]).toBe('1234.57');
		expect(texts[2]).toMatch(/^#+$/u);
		expect(texts[3]).toMatch(/^#+$/u);
		expect(texts[4]).toBe('long text value');
	});

	it('fits a number in a wrapped cell as in any other cell', async () => {
		expect(await printed([{ value: 48.06425, width: 6, alignment: { wrapText: true } }])).toEqual([
			'48.06',
		]);
	});

	it('fits a number turned a quarter turn to the row height', async () => {
		const texts = await printed([
			{ value: 48.06425, width: 9, alignment: { textRotation: 90 }, height: 30 },
			{ value: 1234.567, width: 9, numFmt: '0.00', alignment: { textRotation: 90 }, height: 30 },
			{ value: 1234.567, width: 9, numFmt: '0.00', alignment: { textRotation: 90 }, height: 45 },
		]);
		expect(texts[0]).toBe('48.1');
		expect(texts[1]).toMatch(/^#+$/u);
		expect(texts[2]).toBe('1234.57');
	});
});
