import { expect, it } from 'vitest';
import { getValue, putCell } from '../../cells';
import { internStyle, styleAt } from '../../styles';
import { createWorkbook } from '../../workbook';
import { createCalcEngine } from '../engine';

const cases = [
	['General', 'G', 0, 0],
	['0', 'F0', 0, 0],
	['0.000', 'F3', 0, 0],
	['0.##', 'F2', 0, 0],
	['#,##0.000', ',3', 0, 0],
	['0.0%', 'P1', 0, 0],
	['0.0"%"', 'F1', 0, 0],
	['##0.0E+0', 'S1', 0, 0],
	['# ??/??', 'G', 0, 0],
	['mm-dd-yy', 'D4', 0, 0],
	['d-mmm-yy', 'D1', 0, 0],
	['d-mmm', 'D2', 0, 0],
	['mmm-yy', 'D3', 0, 0],
	['m/d', 'D5', 0, 0],
	['yyyy-mm-dd', 'G', 0, 0],
	['h:mm AM/PM', 'D7', 0, 0],
	['h:mm:ss AM/PM', 'D6', 0, 0],
	['h:mm', 'D9', 0, 0],
	['h:mm:ss', 'D8', 0, 0],
	['mm:ss', 'G', 0, 0],
	['[h]:mm:ss', 'G', 0, 0],
	['@', 'G', 0, 0],
	['$#,##0_);($#,##0)', 'C0', 0, 0],
	['$#,##0.00_);[Red]($#,##0.00)', 'C2-', 1, 0],
	['0;[Color10]0', 'F0-', 1, 0],
	['[Red]0.00', 'F2', 0, 0],
	['(0.00)', 'F2()', 0, 1],
	['\\(0.00\\)', 'F2()', 0, 1],
	['0;[Blue](0)', 'F0-', 1, 0],
	['"("0")"', 'F0', 0, 0],
	['0.00" kg"', 'F2', 0, 0],
] as const;

it.each(cases)(
	'matches Excel CELL number format metadata for %s',
	(format, code, color, parentheses) => {
		const workbook = createWorkbook({ sheets: ['Entry', 'Report'] });
		const [source, report] = workbook.sheets;
		const styleId = internStyle(workbook, { ...styleAt(workbook, 0), numFmt: format });
		putCell(source!, 0, 0, { value: -123.456, styleId });
		putCell(source!, 1, 0, { value: 100 });
		putCell(report!, 0, 0, { value: null, formula: 'CELL("format",Entry!A1:A2)' });
		putCell(report!, 0, 1, { value: null, formula: 'CELL("color",Entry!A1)' });
		putCell(report!, 0, 2, { value: null, formula: 'CELL("parentheses",Entry!A1)' });
		createCalcEngine(workbook).recalculateAll();
		expect([0, 1, 2].map((col) => getValue(report!, 0, col))).toEqual([code, color, parentheses]);
		expect(getValue(source!, 0, 0)).toBe(-123.456);
	},
);

it('reads the style even when the referenced cell contains a formula error', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const styleId = internStyle(workbook, { ...styleAt(workbook, 0), numFmt: '0.000' });
	putCell(sheet, 0, 0, { value: null, formula: 'NA()', styleId });
	putCell(sheet, 0, 1, { value: null, formula: 'CELL("format",A1)' });
	createCalcEngine(workbook).recalculateAll();
	expect(getValue(sheet, 0, 1)).toBe('F3');
});
