// Cells of a shared formula and references to linked workbooks in an .xlsb copy
// ([MS-XLSB] 2.4.798 BrtShrFmla, 2.4.6 BrtArrFmla, 2.5.98.40 PtgExp, 2.4.672 BrtExternSheet).
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { loadWorkbook, saveWorkbook } from '../load';
import { RT } from './ids';
import { readRecords } from './records';
import { cell, f64, parsed, part, record, u16, u32 } from './records-fixtures';
import { formulaSheetIndexes } from './source';
import { readBook } from './workbook';
import { formulaRecord, ordinaryFormulaHeader } from './write-formula';
import { SheetLinks } from './write-sheet-links';

const main = 'xl/workbook.bin';
const sheetPart = 'xl/worksheets/sheet1.bin';
const options = { fileName: 'copy.xlsb' };
const row = (index: number) => [
	...u32(index),
	...u32(0),
	...u16(300),
	...u16(0),
	0,
	...u32(1),
	...u32(0),
	...u32(2),
];
const exp = (r: number, c: number) => parsed([0x01, ...u32(r)], u32(c));
/** `=A(row)+1` with a reference relative to the cell (PtgRefN, one column left). */
const plusOne = parsed([0x4c, ...u32(0), ...u16(0xffff), 0x1e, ...u16(1), 0x03]);

/** Sheet1 holding A1:A3 = 1..3 and B1:B3 = A+1, shared (or an array formula) from B1. */
async function groupBook(type: number) {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL('../__fixtures__/xlsb/linked-formulas.xlsb', import.meta.url)),
	);
	const records = readRecords(await zip.file(sheetPart)!.async('uint8array'), sheetPart, 1000);
	const begin = records.findIndex((r) => r.type === RT.beginSheetData);
	const end = records.findIndex((r) => r.type === RT.endSheetData);
	const copy = (list: typeof records) => list.map((r) => record(r.type, [...r.data]));
	const rows = [0, 1, 2].flatMap((r) => [
		record(RT.rowHdr, row(r)),
		record(RT.cellReal, cell(0), f64(r + 1)),
		record(RT.fmlaNum, cell(1), f64(r + 2), u16(0), exp(0, 1)),
		...(r === 0
			? [
					record(
						type,
						[...u32(0), ...u32(2), ...u32(1), ...u32(1)],
						type === RT.arrFmla ? [0] : [],
						type === RT.arrFmla ? parsed([0x1e, ...u16(7)]) : plusOne,
					),
				]
			: []),
	]);
	const head = copy(records.slice(0, begin + 1)).map((bytes, i) =>
		records[i]!.type === RT.wsDim ? record(RT.wsDim, u32(0), u32(2), u32(0), u32(1)) : bytes,
	);
	zip.file(sheetPart, part(...head, ...rows, ...copy(records.slice(end))));
	// The row index of the original sheet no longer fits; a sheet may have none.
	zip.remove('xl/worksheets/_rels/sheet1.bin.rels');
	return loadWorkbook(await zip.generateAsync({ type: 'uint8array' }), options);
}

describe('shared formulas in a binary copy', () => {
	it('lets a member take its own formula or value and keeps the others', async () => {
		const book = await groupBook(RT.shrFmla);
		const sheet = book.sheets[0]!;
		expect(getCell(sheet, 2, 1)?.formula).toBe('A3+1');
		putCell(sheet, 1, 1, { formula: 'A2*10', value: 20, legacyFormula: true });
		putCell(sheet, 2, 1, { value: 9 });
		const again = (await loadWorkbook(await saveWorkbook(book, 'xlsb'), options)).sheets[0]!;
		expect(getCell(again, 0, 1)).toMatchObject({ formula: 'A1+1', value: 2 });
		expect(getCell(again, 1, 1)).toMatchObject({ formula: 'A2*10', value: 20 });
		expect(getCell(again, 2, 1)).toEqual({ value: 9 });
	});

	it('refuses to change the cell that carries the shared formula', async () => {
		const book = await groupBook(RT.shrFmla);
		putCell(book.sheets[0]!, 0, 1, { value: 1 });
		await expect(saveWorkbook(book, 'xlsb')).rejects.toThrow(/preserved/);
	});

	it('refuses to change a member of an array formula', async () => {
		const book = await groupBook(RT.arrFmla);
		putCell(book.sheets[0]!, 2, 1, { value: 1 });
		await expect(saveWorkbook(book, 'xlsb')).rejects.toThrow();
	});

	it('accepts a PtgExp only when its shared formula was read', () => {
		const bytes = new Uint8Array([...cell(1), ...f64(3), ...u16(0), ...exp(4, 1)]);
		expect(ordinaryFormulaHeader(RT.fmlaNum, bytes, 'p', new Set(['4,1']))).toHaveLength(8);
		expect(() => ordinaryFormulaHeader(RT.fmlaNum, bytes, 'p', new Set(['4,2']))).toThrow();
		const bare = new Uint8Array([...cell(1), ...f64(3), ...u16(0), ...parsed([0x01, ...u32(4)])]);
		expect(() => ordinaryFormulaHeader(RT.fmlaNum, bare, 'p', new Set(['4,1']))).toThrow();
	});
});

describe('references to linked workbooks in a binary copy', () => {
	/** Links: another workbook with sheets Jan and Feb, then this workbook. Xti 0 is [1]Jan. */
	const links = () => {
		const bytes = part(
			record(RT.bundleSh, u32(0), u32(1), u32(0xffffffff), [...u32(1), ...u16(0x53)]),
			record(RT.endBundleShs),
			record(RT.beginExternals),
			record(RT.supBookSrc, [...u32(4), ...[...'rId9'].flatMap((c) => u16(c.charCodeAt(0)))]),
			record(RT.supSelf),
			record(RT.externSheet, u32(1), u32(0), u32(0), u32(0)),
			record(RT.endExternals),
		);
		const book = readBook(bytes, main, 1000);
		book.externalBooks = new Map([[0, { index: 1, names: ['Jan', 'Feb'] }]]);
		const formulaSheets = formulaSheetIndexes(book, new Map([[0, 0]]), new Map([[0, 's']]));
		const source = { main, limits: { maxXmlElements: 1000 }, formulaSheets };
		return { bytes, table: new SheetLinks(source as never) };
	};

	it('reuses and appends Xti entries of a link that is already there', async () => {
		const { bytes, table } = links();
		const header = new Uint8Array(cell(0));
		formulaRecord(header, "[1]Jan!A1+'[1]Feb'!$B$2+S!A1", 3, table);
		formulaRecord(header, 'SUM([1]feb!A1:A3)', 3, table);
		const changed = new Map([[main, bytes]]);
		await table.apply(new JSZip(), changed);
		const after = readBook(changed.get(main)!, main, 1000);
		expect(after.links).toEqual(['external', 'self']);
		expect(after.xti).toEqual([
			{ link: 0, first: 0, last: 0 },
			{ link: 0, first: 1, last: 1 },
			{ link: 1, first: 0, last: 0 },
		]);
	});

	it('refuses a workbook or sheet without a link, and 3D ranges of a link', () => {
		const header = new Uint8Array(cell(0));
		for (const formula of ['[2]Jan!A1', '[1]Mar!A1', 'SUM([1]Jan:Feb!A1)'])
			expect(() => formulaRecord(header, formula, 1, links().table)).toThrow();
	});
});
