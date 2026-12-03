// The insert guard refused every row insert on a sheet holding a whole-column
// validation, conditional format, auto-filter, print area or x14 extension rule (B:B reaches the
// last row), and every column insert on a sheet holding a whole-row rule, although nothing sits at
// the edge and `shiftSpan` keeps such a rule whole. A range is lost only when it starts inside the
// rows or columns that fall off the grid. An insert at the very start moves the rule's start with
// its cells, and its formulas move with it (`shiftSpan` and the formula rewrite agree). Real cells
// at the edge are still refused.
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;
const REFUSED = /non-empty cells would be pushed off the sheet/;

type Range = { start: { row: number; col: number }; end: { row: number; col: number } };
interface Rule {
	ranges: Range[];
}
interface Sheet {
	dataValidations: Rule[];
	conditionalFormats: Rule[];
	autoFilter?: { range: Range };
	pageSetup?: { printArea?: Range } | undefined;
	preserved: Map<string, string[]>;
}
interface S {
	insertRows(sheet: number, at: number, count: number): void;
	insertColumns(sheet: number, at: number, count: number): void;
	insertCellsShift(sheet: number, range: Range, direction: 'down' | 'right'): void;
	deleteRows(sheet: number, at: number, count: number): void;
	setDataValidation(sheet: number, validation: object | undefined, range: Range): void;
	addConditionalFormat(sheet: number, format: object): void;
	setAutoFilter(sheet: number, range: Range | undefined): void;
	undo(): void;
	redo(): void;
}

const col = (c: number): Range => ({ start: { row: 0, col: c }, end: { row: MAX_ROW, col: c } });
const row = (r: number): Range => ({ start: { row: r, col: 0 }, end: { row: r, col: MAX_COL } });
const rect = (r1: number, c1: number, r2: number, c2: number): Range => ({
	start: { row: r1, col: c1 },
	end: { row: r2, col: c2 },
});

const LIST = { type: 'list', formula1: '"a,b"', allowBlank: true };
const FORMAT = {
	rules: [
		{
			type: 'cellIs',
			operator: 'greaterThan',
			formulas: ['1'],
			style: { font: { bold: true } },
			priority: 1,
		},
	],
};

function open(wb: Workbook = createWorkbook({ sheets: ['S'] })): {
	s: S;
	sheet: Sheet;
	wb: Workbook;
} {
	const session = createEditSession(wb, { autoRowHeight: false });
	return { s: session as unknown as S, sheet: wb.sheets[0] as unknown as Sheet, wb };
}

const ranges = (rules: Rule[]): Range[] => rules.flatMap((r) => r.ranges);

describe('a rule that merely reaches the last row or column no longer blocks an insert', () => {
	it('a whole-column validation: a row insert succeeds in the middle and keeps the rule whole; at the top the rule follows its cells', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, LIST, col(1));
		s.insertRows(0, 3, 2);
		expect(ranges(sheet.dataValidations)).toEqual([col(1)]);
		s.insertRows(0, 0, 1);
		expect(ranges(sheet.dataValidations)).toEqual([rect(1, 1, MAX_ROW, 1)]);
		s.undo();
		expect(ranges(sheet.dataValidations)).toEqual([col(1)]);
		s.redo();
		expect(ranges(sheet.dataValidations)).toEqual([rect(1, 1, MAX_ROW, 1)]);
	});

	it('a whole-column conditional format: a row insert succeeds and the rule stays whole', () => {
		const { s, sheet } = open();
		s.addConditionalFormat(0, { ...FORMAT, ranges: [col(0)] });
		s.insertRows(0, 1, 1);
		s.insertRows(0, 5, 3);
		expect(ranges(sheet.conditionalFormats)).toEqual([col(0)]);
	});

	it('a whole-row validation and conditional format: a column insert succeeds and the rule stays whole', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, LIST, row(2));
		s.addConditionalFormat(0, { ...FORMAT, ranges: [row(0)] });
		s.insertColumns(0, 4, 1);
		s.insertColumns(0, 1, 2);
		expect(ranges(sheet.dataValidations)).toEqual([row(2)]);
		expect(ranges(sheet.conditionalFormats)).toEqual([row(0)]);
	});

	it('a rule with a relative formula stays consistent with its cells on an insert at the top', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, { type: 'custom', formula1: 'COUNTIF($B:$B,C1)=1' }, col(2));
		s.addConditionalFormat(0, {
			ranges: [col(0)],
			rules: [
				{ type: 'expression', formula: '$B1>5', style: { font: { bold: true } }, priority: 1 },
			],
		});
		s.insertRows(0, 0, 1);
		// The range starts one row down with its cells, and each formula refers to its own row.
		expect(ranges(sheet.dataValidations)).toEqual([rect(1, 2, MAX_ROW, 2)]);
		expect((sheet.dataValidations[0] as unknown as { formula1: string }).formula1).toBe(
			'COUNTIF($B:$B,C2)=1',
		);
		expect(ranges(sheet.conditionalFormats)).toEqual([rect(1, 0, MAX_ROW, 0)]);
		expect(
			(sheet.conditionalFormats[0] as unknown as { rules: { formula: string }[] }).rules[0]!
				.formula,
		).toBe('$B2>5');
	});

	it('a whole-column auto-filter and print area do not block a row insert', () => {
		const { s, sheet } = open();
		s.setAutoFilter(0, col(1));
		sheet.pageSetup = { printArea: col(2) } as unknown as Sheet['pageSetup'];
		s.insertRows(0, 2, 1);
		expect(sheet.autoFilter?.range).toEqual(col(1));
		expect(sheet.pageSetup?.printArea).toEqual(col(2));
		s.insertRows(0, 0, 1);
		expect(sheet.pageSetup?.printArea).toEqual(rect(1, 2, MAX_ROW, 2));
	});

	it('a whole-column auto-filter keeps its header row: an insert above it moves the range down with the data', () => {
		const { s, sheet, wb } = open();
		putCell(wb.sheets[0]!, 0, 1, { value: 'Header' });
		putCell(wb.sheets[0]!, 1, 1, { value: 'a' });
		s.setAutoFilter(0, col(1));
		s.insertRows(0, 0, 2);
		expect(sheet.autoFilter?.range).toEqual(rect(2, 1, MAX_ROW, 1));
		expect(getCell(wb.sheets[0]!, 2, 1)?.value).toBe('Header');
	});

	it('cell inserts: a whole-column rule inside the band stays whole, one outside the band is not refused or moved', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, LIST, col(1));
		s.insertCellsShift(0, rect(2, 1, 2, 1), 'down');
		expect(ranges(sheet.dataValidations)).toEqual([col(1)]);
		s.insertCellsShift(0, rect(0, 1, 0, 1), 'down');
		expect(ranges(sheet.dataValidations)).toEqual([rect(1, 1, MAX_ROW, 1)]);
		// A rule that starts in the rows pushed off the grid, in a column the band does not cover.
		const outside = open();
		outside.s.setDataValidation(0, LIST, rect(MAX_ROW, 1, MAX_ROW, 1));
		outside.s.insertCellsShift(0, rect(2, 3, 2, 3), 'down');
		expect(ranges(outside.sheet.dataValidations)).toEqual([rect(MAX_ROW, 1, MAX_ROW, 1)]);
	});

	it('a rule imported from a file with sqref="B:B" does not block either axis', async () => {
		const source = createWorkbook({ sheets: ['S'] });
		const written = source.sheets[0] as unknown as Sheet;
		written.dataValidations.push({ ranges: [col(1)], ...LIST } as never);
		written.conditionalFormats.push({ ranges: [col(0), row(0)], ...FORMAT } as never);
		const imported = await loadXlsx(await saveXlsx(source));
		const sheet = imported.sheets[0] as unknown as Sheet;
		expect(ranges(sheet.dataValidations)).toEqual([col(1)]);
		expect(ranges(sheet.conditionalFormats)).toEqual([col(0), row(0)]);
		const { s } = open(imported);
		s.insertRows(0, 1, 1);
		s.insertColumns(0, 1, 1);
		expect(ranges(sheet.dataValidations)).toEqual([col(2)]);
		expect(ranges(sheet.conditionalFormats)).toEqual([col(0), row(0)]);
	});

	it('x14 extension rules on a whole column do not block a row insert', () => {
		const { s, sheet } = open();
		sheet.preserved.set('extLst', [
			'<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
				'<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>"a,b"</xm:f></x14:formula1><xm:sqref>B:B</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
		]);
		s.insertRows(0, 1, 1);
		expect(sheet.preserved.get('extLst')?.join('')).toMatch(
			/<xm:sqref>(B:B|B1:B1048576)<\/xm:sqref>/,
		);
	});

	it('a range that reaches the edge but is not whole-column is clamped, not refused', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, LIST, rect(4, 1, MAX_ROW, 1));
		s.insertRows(0, 2, 3);
		expect(ranges(sheet.dataValidations)).toEqual([rect(7, 1, MAX_ROW, 1)]);
	});
});

describe('content that would really be lost is still refused', () => {
	it('a cell in the last row refuses a row insert, in the last column a column insert', () => {
		const rows = open();
		putCell(rows.wb.sheets[0]!, MAX_ROW, 0, { value: 1 });
		expect(() => rows.s.insertRows(0, 0, 1)).toThrow(REFUSED);
		const cols = open();
		putCell(cols.wb.sheets[0]!, 0, MAX_COL, { value: 1 });
		expect(() => cols.s.insertColumns(0, 0, 1)).toThrow(REFUSED);
	});

	it('a whole-column rule does not hide a real cell at the edge', () => {
		const { s, wb } = open();
		s.setDataValidation(0, LIST, col(1));
		putCell(wb.sheets[0]!, MAX_ROW, 3, { value: 1 });
		expect(() => s.insertRows(0, 0, 1)).toThrow(REFUSED);
	});

	it('a rule that sits wholly in the rows pushed off the grid is still refused', () => {
		const { s } = open();
		s.setDataValidation(0, LIST, rect(MAX_ROW, 1, MAX_ROW, 1));
		expect(() => s.insertRows(0, 0, 1)).toThrow(REFUSED);
		const cols = open();
		cols.s.addConditionalFormat(0, { ...FORMAT, ranges: [rect(0, MAX_COL, 3, MAX_COL)] });
		expect(() => cols.s.insertColumns(0, 0, 1)).toThrow(REFUSED);
	});

	it('an auto-filter, a print area and an x14 rule that start in the rows that fall off are refused too', () => {
		const filter = open();
		filter.sheet.autoFilter = { range: rect(MAX_ROW - 1, 1, MAX_ROW, 1) };
		expect(() => filter.s.insertRows(0, 0, 2)).toThrow(REFUSED);
		const area = open();
		area.sheet.pageSetup = {
			printArea: rect(MAX_ROW, 2, MAX_ROW, 2),
		} as unknown as Sheet['pageSetup'];
		expect(() => area.s.insertRows(0, 0, 1)).toThrow(REFUSED);
		const x14 = open();
		x14.sheet.preserved.set('extLst', [
			'<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
				'<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>"a,b"</xm:f></x14:formula1><xm:sqref>B1048576</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
		]);
		expect(() => x14.s.insertRows(0, 0, 1)).toThrow(REFUSED);
	});

	it('a cell insert splits a rule it only partly covers, even when the rule starts in the rows that fall off', () => {
		const { s, sheet } = open();
		s.setDataValidation(0, LIST, rect(MAX_ROW, 1, MAX_ROW, 5));
		s.insertCellsShift(0, rect(2, 1, 2, 1), 'down');
		// Column B of the last row falls off the sheet with its cells; the rest of the rule stays.
		expect(ranges(sheet.dataValidations)).toEqual([rect(MAX_ROW, 2, MAX_ROW, 5)]);
	});

	it('a rule starting in the rows that fall off is refused even when it reaches the edge', () => {
		const { s } = open();
		s.setDataValidation(0, LIST, rect(MAX_ROW - 1, 1, MAX_ROW, 1));
		expect(() => s.insertRows(0, 0, 2)).toThrow(REFUSED);
		expect(() => s.insertRows(0, 0, 1)).not.toThrow();
	});
});
