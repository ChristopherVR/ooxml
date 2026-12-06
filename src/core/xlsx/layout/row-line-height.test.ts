import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { internStyle } from '../styles';
import { createWorkbook, defaultCellStyle } from '../workbook';
import { approximateMeasure, autoFitRowHeight } from './row-autofit';
import { lineHeightPoints } from './row-line-height';

const SIZES = [11, 12, 13, 14, 16, 18, 20, 24, 28, 36];

/** Excel 16 at 96 dpi: `Rows(n).RowHeight` of one cell per family and size, no saved heights. */
const EXCEL_ROWS: Record<string, number[]> = {
	Arial: [15, 15.75, 16.5, 18, 20.25, 23.25, 25.5, 30, 34.5, 44.25],
	'Times New Roman': [15, 15.75, 16.5, 18.75, 20.25, 23.25, 26.25, 30.75, 35.25, 45.75],
	Verdana: [15, 15.75, 16.5, 18, 19.5, 22.5, 24.75, 29.25, 35.25, 45.75],
	Tahoma: [15, 15.75, 16.5, 18, 19.5, 22.5, 25.5, 30, 34.5, 44.25],
	Cambria: [15, 15.75, 16.5, 18, 20.25, 22.5, 25.5, 30, 34.5, 45],
	'Segoe UI': [16.5, 17.25, 18.75, 20.25, 25.5, 26.25, 30.75, 37.5, 40.5, 52.5],
	'Courier New': [15, 15.75, 17.25, 18.75, 21, 24, 26.25, 31.5, 36, 46.5],
	Georgia: [15, 15.75, 16.5, 18, 20.25, 23.25, 25.5, 30, 34.5, 45],
};

describe('lineHeightPoints by font family', () => {
	it("matches Excel's rows for each family (over the 15 pt default row)", () => {
		for (const [family, rows] of Object.entries(EXCEL_ROWS)) {
			const fitted = SIZES.map((size) => Math.max(15, lineHeightPoints(size, family)));
			expect([family, fitted]).toEqual([family, rows]);
		}
	});

	it('keeps Calibri, its look-alikes and unmeasured families on the Calibri table', () => {
		for (let size = 1; size <= 100; size += 0.5) {
			const calibri = lineHeightPoints(size);
			expect(lineHeightPoints(size, 'Calibri')).toBe(calibri);
			expect(lineHeightPoints(size, 'Calibri Light')).toBe(calibri);
			expect(lineHeightPoints(size, 'No Such Font')).toBe(calibri);
		}
		expect(lineHeightPoints(11, 'Calibri')).toBe(15);
		expect(lineHeightPoints(28, 'Calibri')).toBe(36.75);
	});

	it('matches family names in any case and spacing', () => {
		expect(lineHeightPoints(13, ' ARIAL ')).toBe(16.5);
		expect(lineHeightPoints(11, 'segoe ui')).toBe(16.5);
	});

	it('scales sizes past the table and stays on whole pixels', () => {
		const at72 = lineHeightPoints(72, 'Verdana');
		const at144 = lineHeightPoints(144, 'Verdana');
		expect(at144).toBeGreaterThan(at72 * 1.9);
		expect(at144).toBeLessThan(at72 * 2.1);
		for (const size of [2, 7.5, 13.5, 100]) {
			expect((lineHeightPoints(size, 'Arial') / 0.75) % 1).toBe(0);
		}
	});
});

describe('autoFitRowHeight by font family', () => {
	it('sizes a row to the family of its cells, not only their size', () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0];
		if (!sheet) throw new Error('no sheet');
		const base = defaultCellStyle();
		const { scheme: _theme, ...plain } = base.font;
		const font = (name: string, size: number) =>
			internStyle(wb, { ...base, font: { ...plain, name, size } });
		putCell(sheet, 0, 0, { value: 'Arial', styleId: font('Arial', 13) });
		putCell(sheet, 1, 0, { value: 'Calibri', styleId: font('Calibri', 13) });
		putCell(sheet, 2, 0, { value: 'Verdana', styleId: font('Verdana', 16) });
		putCell(sheet, 3, 0, {
			value: 'rich',
			styleId: font('Calibri', 11),
			richText: [{ text: 'ri' }, { text: 'ch', font: { name: 'Segoe UI', size: 11 } }],
		});
		expect(autoFitRowHeight(wb, 0, 0, approximateMeasure)).toBe(16.5);
		expect(autoFitRowHeight(wb, 0, 1, approximateMeasure)).toBe(17.25);
		expect(autoFitRowHeight(wb, 0, 2, approximateMeasure)).toBe(19.5);
		expect(autoFitRowHeight(wb, 0, 3, approximateMeasure)).toBe(16.5);
	});
});

/**
 * Excel 16, `Rows(n).RowHeight` after AutoFit of one cell per family, face and size, measured at
 * 144 dpi and read at the same pixel em for 96 dpi (sizes whose pixel em is whole at 96 dpi).
 */
const FACE_SIZES = [15, 22.5, 30, 45, 54];
const EXCEL_FACE_ROWS: Record<string, Record<string, number[]>> = {
	Arial: {
		regular: [18.75, 28.5, 37.5, 55.5, 66.75],
		bold: [19.5, 28.5, 37.5, 56.25, 67.5],
		italic: [19.5, 28.5, 37.5, 56.25, 66.75],
		'bold italic': [19.5, 28.5, 37.5, 55.5, 66.75],
	},
	'Times New Roman': {
		regular: [19.5, 28.5, 38.25, 57.75, 69],
		bold: [19.5, 28.5, 37.5, 57, 68.25],
		italic: [19.5, 28.5, 38.25, 57.75, 69],
		'bold italic': [20.25, 27.75, 37.5, 57, 68.25],
	},
	'Courier New': {
		regular: [19.5, 29.25, 39, 57.75, 69.75],
		bold: [20.25, 30, 39.75, 59.25, 71.25],
		italic: [20.25, 29.25, 39, 57.75, 69.75],
		'bold italic': [20.25, 30, 39.75, 59.25, 71.25],
	},
};

describe('lineHeightPoints by face', () => {
	it("matches Excel's bold, italic and bold italic rows", () => {
		for (const [family, faces] of Object.entries(EXCEL_FACE_ROWS)) {
			for (const [face, rows] of Object.entries(faces)) {
				const style = { bold: face.includes('bold'), italic: face.includes('italic') };
				const fitted = FACE_SIZES.map((size) => lineHeightPoints(size, family, style));
				expect([family, face, fitted]).toEqual([family, face, rows]);
			}
		}
	});

	it('keeps Calibri and unmeasured families on the regular rows in every face', () => {
		const faces = [{ bold: true }, { italic: true }, { bold: true, italic: true }, {}];
		for (let size = 1; size <= 100; size += 0.5) {
			const calibri = lineHeightPoints(size);
			for (const face of faces) {
				expect(lineHeightPoints(size, 'Calibri', face)).toBe(calibri);
				expect(lineHeightPoints(size, 'No Such Font', face)).toBe(calibri);
			}
		}
	});

	it('adds the face to the rows measured at 96 dpi and scales it past the table', () => {
		// Arial 12 is 21 px at 96 dpi; its bold face is a pixel taller at that pixel em.
		expect(lineHeightPoints(12, 'Arial')).toBe(15.75);
		expect(lineHeightPoints(12, 'Arial', { bold: true })).toBe(16.5);
		// Times New Roman bold at 144 pt: the regular row less about twice the 72 pt difference.
		const regular = lineHeightPoints(144, 'Times New Roman');
		const bold = lineHeightPoints(144, 'Times New Roman', { bold: true });
		expect(regular - bold).toBeGreaterThanOrEqual(1.5);
		expect(regular - bold).toBeLessThanOrEqual(3);
		expect((bold / 0.75) % 1).toBe(0);
	});
});

/**
 * Excel 16 at 96 dpi: `Rows(n).RowHeight` after `AutoFit` of 8 and 8.25 pt text (both pixel em 11,
 * the same rows at both sizes), regular, bold, italic and bold italic.
 */
const EXCEL_EM_11_ROWS: Record<string, number[]> = {
	Arial: [11.25, 11.25, 11.25, 10.5],
	'Times New Roman': [11.25, 10.5, 11.25, 11.25],
	Verdana: [10.5, 10.5, 10.5, 10.5],
	Tahoma: [10.5, 10.5, 10.5, 10.5],
	Cambria: [10.5, 10.5, 10.5, 10.5],
	'Segoe UI': [10.5, 10.5, 10.5, 10.5],
	'Courier New': [11.25, 11.25, 12, 11.25],
	Georgia: [11.25, 11.25, 11.25, 11.25],
	'Century Gothic': [13.5, 12.75, 12.75, 12.75],
	Garamond: [11.25, 11.25, 11.25, 11.25],
	'Trebuchet MS': [13.5, 13.5, 13.5, 13.5],
	Aptos: [11.25, 11.25, 11.25, 11.25],
	'Aptos Narrow': [11.25, 11.25, 11.25, 11.25],
	'Aptos Display': [11.25, 11.25, 11.25, 11.25],
	Consolas: [11.25, 11.25, 11.25, 11.25],
	'Lucida Console': [10.5, 10.5, 10.5, 10.5],
	'Comic Sans MS': [12.75, 14.25, 13.5, 12.75],
	Impact: [13.5, 13.5, 13.5, 13.5],
	'Palatino Linotype': [13.5, 13.5, 12.75, 12.75],
	'Book Antiqua': [12.75, 13.5, 13.5, 12.75],
	'Franklin Gothic Medium': [12.75, 12.75, 12.75, 12.75],
	'Arial Narrow': [12.75, 12.75, 12.75, 12.75],
	'Arial Black': [12.75, 12.75, 12.75, 12.75],
	'Microsoft Sans Serif': [10.5, 10.5, 10.5, 10.5],
	'Lucida Sans Unicode': [12.75, 12.75, 12.75, 12.75],
	Century: [12.75, 12.75, 12.75, 12.75],
	'Bookman Old Style': [12.75, 11.25, 13.5, 12.75],
};

describe('lineHeightPoints of 8 pt text', () => {
	const faces = [{}, { bold: true }, { italic: true }, { bold: true, italic: true }];
	it.each(Object.entries(EXCEL_EM_11_ROWS))("matches Excel's rows of %s", (family, rows) => {
		for (const size of [8, 8.25])
			expect(faces.map((face) => lineHeightPoints(size, family, face))).toEqual(rows);
	});
});

describe('autoFitRowHeight by face', () => {
	it('sizes a row to the face of its cells and rich text runs', () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0];
		if (!sheet) throw new Error('no sheet');
		const base = defaultCellStyle();
		const { scheme: _theme, ...plain } = base.font;
		const font = (name: string, size: number, bold = false) =>
			internStyle(wb, { ...base, font: { ...plain, name, size, bold } });
		putCell(sheet, 0, 0, { value: 'regular', styleId: font('Courier New', 30) });
		putCell(sheet, 1, 0, { value: 'bold', styleId: font('Courier New', 30, true) });
		putCell(sheet, 2, 0, {
			value: 'rich',
			styleId: font('Courier New', 30),
			richText: [
				{ text: 'ri' },
				{ text: 'ch', font: { name: 'Courier New', size: 30, bold: true } },
			],
		});
		putCell(sheet, 3, 0, { value: 'bold', styleId: font('Times New Roman', 30, true) });
		expect(autoFitRowHeight(wb, 0, 0, approximateMeasure)).toBe(39);
		expect(autoFitRowHeight(wb, 0, 1, approximateMeasure)).toBe(39.75);
		expect(autoFitRowHeight(wb, 0, 2, approximateMeasure)).toBe(39.75);
		expect(autoFitRowHeight(wb, 0, 3, approximateMeasure)).toBe(37.5);
	});
});
