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
