import { describe, expect, it } from 'vitest';
import { RT } from './ids';
import { readSheet, type SheetReadContext } from './sheet';
import { readBook } from './workbook';
import { cell, f64, parsed, part, record, u16, u32, u8, wide } from './records-fixtures';

const context = (overrides: Partial<SheetReadContext> = {}): SheetReadContext => ({
	part: 'xl/worksheets/sheet1.bin',
	maxRecords: 1000,
	strings: [{ text: 'shared' }],
	fonts: [],
	styleOf: (xf) => (xf === 3 ? 2 : 0),
	formulas: { sheetPrefix: () => undefined, name: () => undefined, nameX: () => undefined },
	relTarget: (id) => (id === 'rId1' ? 'https://example.test/' : undefined),
	...overrides,
});

const row = (index: number, height = 290, flags = 0, xf = 0) => [
	...u32(index),
	...u32(xf),
	...u16(height),
	...u16(flags),
	0,
	...u32(0),
];
const refN = (rowOffset: number, colField: number) => [
	0x4c,
	...u32(rowOffset >>> 0),
	...u16(colField),
];

describe('readSheet', () => {
	it('reads every cell record', () => {
		const bytes = part(
			record(RT.rowHdr, row(0)),
			record(RT.cellRk, cell(0, 3), u32(0x40080000)),
			record(RT.cellReal, cell(1), f64(0.1)),
			record(RT.cellBool, cell(2), u8(1)),
			record(RT.cellError, cell(3), u8(0x2a)),
			record(RT.cellSt, cell(4), wide('inline')),
			record(RT.cellIsst, cell(5), u32(0)),
			record(RT.cellIsst, cell(6), u32(9)),
			record(RT.cellBlank, cell(7, 3)),
			record(RT.cellBlank, cell(8)),
			record(RT.cellRString, cell(9), [1], wide('ab'), u32(1), u16(1), u16(0)),
		);
		const { sheet, report } = readSheet(bytes, 'S', 1, context({ fonts: [{ bold: true }] }));
		const cells = sheet.rows.get(0)!;
		expect(cells.get(0)).toEqual({ value: 3, styleId: 2 });
		expect(cells.get(1)?.value).toBe(0.1);
		expect(cells.get(2)?.value).toBe(true);
		expect(cells.get(3)?.value).toEqual({ error: '#N/A' });
		expect(cells.get(4)?.value).toBe('inline');
		expect(cells.get(5)?.value).toBe('shared');
		expect(cells.has(6)).toBe(false);
		expect(cells.get(7)).toEqual({ value: null, styleId: 2 });
		expect(cells.has(8)).toBe(false);
		expect(cells.get(9)?.richText).toEqual([{ text: 'a' }, { text: 'b', font: { bold: true } }]);
		expect(report.missingStrings).toBe(1);
	});

	it('gives each cell of a shared formula its own references', () => {
		const exp = (r: number) => parsed([0x01, ...u32(r)], u32(1));
		const bytes = part(
			record(RT.rowHdr, row(1)),
			record(RT.fmlaNum, cell(1), f64(4), u16(0), exp(1)),
			// BrtShrFmla B2:B3 = A(row) + 1 written as PtgRefN (same row, one column left).
			record(
				RT.shrFmla,
				u32(1),
				u32(2),
				u32(1),
				u32(1),
				parsed([...refN(0, 0xffff), 0x1e, ...u16(1), 0x03]),
			),
			record(RT.rowHdr, row(2)),
			record(RT.fmlaNum, cell(1), f64(5), u16(0), exp(1)),
		);
		const { sheet, report } = readSheet(bytes, 'S', 1, context());
		expect(sheet.rows.get(1)?.get(1)).toMatchObject({
			value: 4,
			formula: 'A2+1',
			legacyFormula: true,
		});
		expect(sheet.rows.get(2)?.get(1)).toMatchObject({ value: 5, formula: 'A3+1' });
		expect(report.undecodedFormulas).toBe(0);
	});

	it('finds a shared formula whose first cell is not the corner of its range', () => {
		const exp = parsed([0x01, ...u32(1)], u32(2));
		const bytes = part(
			record(RT.rowHdr, row(1)),
			record(RT.fmlaNum, cell(2), f64(4), u16(0), exp),
			// The range B2:C3 is a bound: B2 has no formula and C2 carries the shared one.
			record(
				RT.shrFmla,
				u32(1),
				u32(2),
				u32(1),
				u32(2),
				parsed([...refN(0, 0xffff), 0x1e, ...u16(1), 0x03]),
			),
			record(RT.rowHdr, row(2)),
			record(RT.fmlaNum, cell(1), f64(5), u16(0), exp),
		);
		const { sheet, report } = readSheet(bytes, 'S', 1, context());
		expect(sheet.rows.get(1)?.get(2)?.formula).toBe('B2+1');
		expect(sheet.rows.get(2)?.get(1)?.formula).toBe('A3+1');
		expect(report.undecodedFormulas).toBe(0);
	});

	it('keeps the cached value of a formula it cannot decode and counts it', () => {
		const bytes = part(
			record(RT.rowHdr, row(0)),
			record(
				RT.fmlaString,
				cell(0),
				wide('cached'),
				u16(0),
				parsed([0x18, 0x19, ...new Array(12).fill(0)]),
			),
		);
		const { sheet, report } = readSheet(bytes, 'S', 1, context());
		expect(sheet.rows.get(0)?.get(0)).toEqual({ value: 'cached' });
		expect(report.undecodedFormulas).toBe(1);
	});

	it('reads row and column formats, merges, links, view and protection', () => {
		const bytes = part(
			record(
				RT.wsProp,
				[0xc9, 4, 2],
				[0x05, 0xff, 0, 0, 0x12, 0x34, 0x56, 0xff],
				u32(0),
				u32(0),
				wide(''),
			),
			record(RT.wsView, u16(0x3dc & ~0x04), u32(2), u32(4), u32(1), u32(0), u16(150)),
			record(RT.wsFmtInfo, u32(0xffffffff), u16(10), u16(300), u16(0), [0, 0]),
			record(RT.colInfo, u32(2), u32(4), u32(20 * 256), u32(3), u16(0x0103)),
			record(RT.rowHdr, row(3, 600, 0x2000 | 0x1000 | 0x0200 | 0x4000, 3)),
			record(RT.mergeCell, u32(0), u32(1), u32(0), u32(2)),
			record(RT.mergeCell, u32(0), u32(2_000_000), u32(0), u32(0)),
			record(
				RT.hLink,
				u32(5),
				u32(5),
				u32(0),
				u32(0),
				wide('rId1'),
				wide(''),
				wide('tip'),
				wide(''),
			),
			record(
				RT.hLink,
				u32(6),
				u32(6),
				u32(0),
				u32(0),
				u32(0xffffffff),
				wide('Sheet2!A1'),
				wide(''),
				wide(''),
			),
			record(
				RT.sheetProtection,
				u16(0xcc3d),
				u32(1),
				...[1, 1, 1, 0, 0, 0, 0, 0, 0, 0, 1, 1, 0, 0, 1].map(u32),
			),
		);
		const { sheet } = readSheet(bytes, 'S', 1, context());
		expect(sheet.tabColor).toEqual({ rgb: 'FF123456' });
		expect(sheet.view).toMatchObject({ showGridLines: false, mode: 'pageLayout', zoom: 150 });
		expect(sheet.view.topLeft).toEqual({ row: 4, col: 1 });
		expect(sheet.defaultRowHeight).toBe(15);
		expect(sheet.format).toEqual({ baseColWidth: 10 });
		expect(sheet.columns).toEqual([
			{ min: 2, max: 4, width: 20, hidden: true, customWidth: true, outlineLevel: 1, styleId: 2 },
		]);
		expect(sheet.rowInfo.get(3)).toEqual({
			height: 30,
			customHeight: true,
			hidden: true,
			outlineLevel: 2,
			styleId: 2,
		});
		expect(sheet.merges).toEqual([{ start: { row: 0, col: 0 }, end: { row: 1, col: 2 } }]);
		expect(sheet.hyperlinks).toEqual([
			{
				range: { start: { row: 5, col: 0 }, end: { row: 5, col: 0 } },
				target: 'https://example.test/',
				tooltip: 'tip',
			},
			{ range: { start: { row: 6, col: 0 }, end: { row: 6, col: 0 } }, location: 'Sheet2!A1' },
		]);
		expect(sheet.protection).toEqual({
			sheet: true,
			passwordHash: 'CC3D',
			// Every allowed action is listed, as the SpreadsheetML reader lists them.
			allow: [
				'formatCells',
				'objects',
				'scenarios',
				'selectLockedCells',
				'selectUnlockedCells',
				'sort',
			],
		});
	});

	it('reports conditional formatting, validation and filter criteria', () => {
		const bytes = part(
			record(RT.beginCondFormatting, u32(0)),
			record(RT.beginAFilter, u32(0), u32(4), u32(0), u32(1)),
			record(163, u32(0)),
			record(162),
			record(RT.beginDVals, u32(0)),
		);
		const { sheet, report } = readSheet(bytes, 'S', 1, context());
		expect(sheet.autoFilter).toEqual({
			range: { start: { row: 0, col: 0 }, end: { row: 4, col: 1 } },
		});
		// Conditional formats are read now; this block is truncated, so it is reported as incomplete.
		expect([...report.unsupported]).toEqual([
			'filter criteria',
			'data validation',
			'some conditional formatting rules or settings',
		]);
	});
});

describe('readBook', () => {
	it('reads the date system, sheets, active tab, calculation and names', () => {
		const bytes = part(
			record(RT.wbProp, u32(0x01), u32(0), wide('')),
			record(RT.bookView, ...Array.from({ length: 6 }, () => u32(0)), u32(1), [0]),
			record(RT.bundleSh, u32(0), u32(1), wide('rId1'), wide('One')),
			record(RT.bundleSh, u32(2), u32(2), wide('rId2'), wide('Two')),
			record(RT.calcProp, u32(1), u32(0), u32(50), f64(0.01), u32(1), u16(0x05)),
			record(
				RT.name,
				u32(0x20001),
				[0],
				u32(0xffffffff),
				wide('_xlfn.X'),
				parsed([0x1c, 0x1d]),
				u32(0xffffffff),
			),
		);
		const book = readBook(bytes, 'xl/workbook.bin', 100);
		expect(book.date1904).toBe(true);
		expect(book.activeTab).toBe(1);
		expect(book.sheets).toEqual([
			{ name: 'One', relId: 'rId1', sheetId: 1, state: 'visible' },
			{ name: 'Two', relId: 'rId2', sheetId: 2, state: 'veryHidden' },
		]);
		expect(book.calcMode).toBe('manual');
		expect(book.refMode).toBe('R1C1');
		expect(book.iterate).toEqual({ count: 50, delta: 0.01 });
		expect(book.fullCalcOnLoad).toBe(true);
		expect(book.names[0]).toMatchObject({ name: '_xlfn.X', hidden: true, function: true });
	});
});
