// The .xlsb reader against Excel itself: `excel-features.xlsb` and `excel-features.xlsx` are the
// same workbook saved by Excel 16 in both formats (`__fixtures__/xlsb/generate-excel-xlsb.ps1`), so
// every cell, style, formula and sheet property read from the binary file must equal what the
// SpreadsheetML reader reads from the XML one, except where a difference is reported.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { listValidationOptions } from '../edit/index';
import { loadWorkbook, saveWorkbook } from '../load';
import type { Cell, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { loadXlsb } from './read';

const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/xlsb/${name}`, import.meta.url));

/** JSON with sorted keys, so property order never matters. */
const canonical = (value: unknown): string =>
	JSON.stringify(value, (_key, item: unknown) =>
		item && typeof item === 'object' && !Array.isArray(item)
			? Object.fromEntries(
					Object.entries(item as Record<string, unknown>).sort(([a], [b]) => a.localeCompare(b)),
				)
			: item,
	);

/** A cell with its resolved style in place of the style id (ids differ between the readers). */
const resolved = (cell: Cell | undefined, book: Workbook) =>
	cell && {
		...cell,
		styleId: undefined,
		style: cell.styleId ? book.styles[cell.styleId] : undefined,
	};

/** Blank, unformatted cells (the XML reader keeps them inside merges). */
const isBlank = (cell: Cell | undefined) =>
	!cell || (cell.value === null && !cell.formula && !cell.styleId);

let binary: Workbook;
let xml: Workbook;
beforeAll(async () => {
	binary = await loadXlsb(fixture('excel-features.xlsb'));
	xml = await loadXlsx(fixture('excel-features.xlsx'));
}, 60_000);

describe('loadXlsb on an Excel-saved workbook', () => {
	it('reads every sheet with its name and visibility', () => {
		expect(binary.format).toBe('xlsb');
		expect(binary.sheets.map((sheet) => [sheet.name, sheet.state])).toEqual([
			['Data', 'visible'],
			['My Sheet', 'visible'],
			['Hidden', 'hidden'],
			['Secret', 'veryHidden'],
		]);
		expect(binary.activeSheet).toBe(xml.activeSheet);
		expect(binary.date1904).toBe(false);
	});

	it('reads the same cells, values, formulas, rich text and styles as the .xlsx', () => {
		const differences: string[] = [];
		xml.sheets.forEach((sheetX, index) => {
			const sheetB = binary.sheets[index]!;
			const keys = new Set<string>();
			for (const sheet of [sheetX, sheetB])
				for (const [row, cells] of sheet.rows)
					for (const col of cells.keys()) keys.add(`${row},${col}`);
			for (const key of keys) {
				const [row, col] = key.split(',').map(Number) as [number, number];
				const cellB = sheetB.rows.get(row)?.get(col);
				const cellX = sheetX.rows.get(row)?.get(col);
				if (isBlank(cellB) && isBlank(cellX)) continue;
				// A structured reference to a table: the value is kept and the loss reported.
				if (sheetX.name === 'My Sheet' && key === '4,6') continue;
				const b = canonical(resolved(cellB, binary));
				const x = canonical(resolved(cellX, xml));
				if (b !== x) differences.push(`${sheetX.name}!${key}\n  xlsb ${b}\n  xlsx ${x}`);
			}
		});
		expect(differences).toEqual([]);
	});

	it('decodes formulas of every kind', () => {
		const formula = (address: [number, number]) =>
			binary.sheets[0]!.rows.get(address[0])?.get(address[1])?.formula;
		expect(formula([1, 7])).toBe('SUM(D2:D4)');
		expect(formula([2, 7])).toBe('IF(H2>1,"big","small")');
		expect(formula([3, 7])).toBe("'My Sheet'!A1*2");
		expect(formula([6, 7])).toBe('IFERROR(VLOOKUP("Pear*",A2:C4,3,FALSE),-1)');
		expect(formula([8, 7])).toBe('CONCAT(A2,"-",A4)');
		expect(formula([9, 7])).toBe('SUM(Totals)+@Rate');
		expect(formula([11, 7])).toBe('SUM(B:B)+SUM(2:2)');
		expect(formula([13, 7])).toBe('SUM({1,2;3,4})');
		expect(formula([14, 7])).toBe('ROUND(C4, 2)');
		expect(formula([16, 7])).toBe('Hidden!A1+SUM(Hidden!A1:A3)');
		expect(formula([9, 12])).toBe('ROWS({"a",TRUE;#N/A,1.5})');
		expect(formula([11, 12])).toBe('XLOOKUP("Pear*",A2:A4,B2:B4,,2)');
		const array = binary.sheets[0]!.rows.get(1)?.get(8);
		expect(array?.formula).toBe('B2:B4*2');
		expect(array?.arrayRange).toEqual({ start: { row: 1, col: 8 }, end: { row: 3, col: 8 } });
	});

	it('reads the same sheet properties as the .xlsx', () => {
		const props = [
			'columns',
			'merges',
			'hyperlinks',
			'comments',
			'view',
			'protection',
			'pageSetup',
			'tabColor',
			'defaultRowHeight',
			'defaultColWidth',
			'format',
		] as const;
		xml.sheets.forEach((sheetX, index) => {
			const sheetB = binary.sheets[index]!;
			for (const prop of props)
				expect(canonical(sheetB[prop]), `${sheetX.name} ${prop}`).toBe(canonical(sheetX[prop]));
			// The xr:uid revision identity exists only in SpreadsheetML; BrtBeginAFilter has none.
			const { uid: _uid, ...filterX } = sheetX.autoFilter ?? {};
			expect(canonical(sheetB.autoFilter ?? {}), `${sheetX.name} autoFilter`).toBe(
				canonical(filterX),
			);
			expect(canonical([...sheetB.rowInfo]), `${sheetX.name} rows`).toBe(
				canonical([...sheetX.rowInfo]),
			);
		});
	});

	it('reads the same defined names, named styles and protection as the .xlsx', () => {
		expect(canonical(binary.definedNames)).toBe(canonical(xml.definedNames));
		expect(binary.namedStyles.map((style) => [style.name, style.builtinId])).toEqual(
			xml.namedStyles.map((style) => [style.name, style.builtinId]),
		);
		expect(binary.structureLocked).toBe(true);
		expect(binary.workbookModernHash).toEqual(xml.workbookModernHash);
		expect(binary.theme).toEqual(xml.theme);
		expect(binary.properties.creator).toBe(xml.properties.creator);
	});

	it('reports what it does not load', () => {
		// Conditional formats, tables and structured references are loaded now, so only the copy
		// notice remains.
		expect(binary.warnings).toEqual([
			'Opened an Excel Binary Workbook (.xlsb) as a converted copy. Save As can also keep supported cell, formatting, view and calculation changes in an .xlsb copy.',
		]);
		expect(binary.sheets[0]!.conditionalFormats).toHaveLength(1);
		expect(binary.sheets[1]!.tables.map((table) => table.name)).toEqual(['Prices']);
		const structured = binary.sheets[1]!.rows.get(4)?.get(6);
		expect(structured?.value).toBe(3);
		expect(structured?.formula).toBe('SUM(Prices[Value])');
	});
});

describe('XLSB inline list data validation', () => {
	it('retains Excel-authored inline list input prompts and all three alert styles', async () => {
		const imported = await loadWorkbook(fixture('excel-list-messages.xlsb'), {
			fileName: 'excel-list-messages.xlsb',
		});
		const control = await loadWorkbook(fixture('excel-list-messages.xlsx'), {
			fileName: 'excel-list-messages.xlsx',
		});
		const expected = control.sheets[0]?.dataValidations;
		expect(expected?.map((rule) => rule.errorStyle)).toEqual([undefined, 'warning', 'information']);
		expect(expected?.map((rule) => rule.promptTitle)).toEqual([
			'Pick color 1',
			'Pick color 2',
			'Pick color 3',
		]);
		expect(imported.sheets[0]?.dataValidations).toEqual(expected);
		expect(imported.warnings.join(' ')).not.toContain('data validation');

		const reopened = await loadWorkbook(await saveWorkbook(imported, 'xlsx'), {
			fileName: 'converted.xlsx',
		});
		expect(reopened.sheets[0]?.dataValidations).toEqual(expected);
	});
	it('matches the native SpreadsheetML twin and survives public XLSX save and reopen', async () => {
		const imported = await loadWorkbook(fixture('excel-features.xlsb'), {
			fileName: 'excel-features.xlsb',
		});
		const control = await loadWorkbook(fixture('excel-features.xlsx'), {
			fileName: 'excel-features.xlsx',
		});
		const validations = imported.sheets[0]?.dataValidations;
		expect(validations).toHaveLength(1);
		expect(validations?.[0]?.formula1).toBe('"TRUE,FALSE"');
		expect(validations).toEqual(control.sheets[0]?.dataValidations);
		expect(imported.warnings.join(' ')).not.toContain('data validation');
		const reopened = await loadWorkbook(await saveWorkbook(imported, 'xlsx'), {
			fileName: 'converted.xlsx',
		});
		expect(reopened.sheets.map((sheet) => sheet.dataValidations)).toEqual(
			control.sheets.map((sheet) => sheet.dataValidations),
		);
	});

	async function variant(listText: string, flags: number) {
		const zip = await JSZip.loadAsync(fixture('excel-features.xlsb'));
		const path = 'xl/worksheets/sheet1.bin';
		const data = await zip.file(path)?.async('nodebuffer');
		if (!data) throw new Error('Missing native test worksheet');
		const list = Buffer.from('TRUE,FALSE', 'utf16le');
		const start = data.indexOf(list);
		expect(start).toBeGreaterThan(47);
		expect(data.lastIndexOf(list)).toBe(start);
		expect(data.readUInt32LE(start - 47)).toBe(0xc0183);
		data.write(listText, start, 20, 'utf16le');
		data.writeUInt32LE(flags, start - 47);
		zip.file(path, data);
		return loadWorkbook(await zip.generateAsync({ type: 'uint8array' }), {
			fileName: 'variant.xlsb',
		});
	}

	it('preserves Unicode literal text and the hidden dropdown flag', async () => {
		const imported = await variant('RÉD,ORANGE', 0x203);
		const rule = imported.sheets[0]?.dataValidations[0];
		expect(rule).toEqual({
			type: 'list',
			ranges: [{ start: { row: 1, col: 5 }, end: { row: 2, col: 5 } }],
			formula1: '"RÉD,ORANGE"',
			showDropDown: false,
		});
		const reopened = await loadWorkbook(await saveWorkbook(imported, 'xlsx'), {
			fileName: 'converted.xlsx',
		});
		expect(reopened.sheets[0]?.dataValidations).toEqual([rule]);
	});

	it('still signals dropped validation for an unsupported alert style and keeps all cells', async () => {
		const imported = await variant('TRUE,FALSE', 0xc01b3);
		expect(imported.sheets[0]?.dataValidations).toEqual([]);
		expect(imported.warnings.join(' ')).toContain('data validation');
		expect(imported.sheets.map((sheet) => sheet.rows)).toEqual(
			binary.sheets.map((sheet) => sheet.rows),
		);
	});
});

describe('XLSB list data validation sourced from absolute cell references', () => {
	it('matches native Excel and keeps the same choices after saving as XLSX', async () => {
		const imported = await loadWorkbook(fixture('excel-list-range.xlsb'), {
			fileName: 'excel-list-range.xlsb',
		});
		const control = await loadWorkbook(fixture('excel-list-range.xlsx'), {
			fileName: 'excel-list-range.xlsx',
		});
		const expected = control.sheets[0]?.dataValidations;
		expect(expected?.map((rule) => rule.formula1)).toEqual(['$D$2:$D$4', '$D$2', '$E$5:$G$5']);
		expect(imported.sheets[0]?.dataValidations).toEqual(expected);
		expect(imported.warnings.join(' ')).not.toContain('data validation');
		const reopened = await loadWorkbook(await saveWorkbook(imported, 'xlsx'), {
			fileName: 'converted.xlsx',
		});
		for (const workbook of [imported, reopened]) {
			expect(workbook.sheets[0]?.dataValidations).toEqual(expected);
			expect(listValidationOptions(workbook, 0, 1, 1)).toEqual(['Red', 'Green', 'Blue']);
			expect(listValidationOptions(workbook, 0, 2, 1)).toEqual(['Red', 'Green', 'Blue']);
			expect(listValidationOptions(workbook, 0, 1, 2)).toBeUndefined();
			expect(listValidationOptions(workbook, 0, 2, 2)).toEqual(['Orange', 'Purple', 'Yellow']);
		}
	});
});

it('edits linked formulas when the native index base is the worksheet data record', async () => {
	const name = 'linked-formulas.xlsb';
	const book = await loadWorkbook(fixture(name), { fileName: name });
	const sheet = book.sheets[0]!;
	expect(getCell(sheet, 0, 0)?.value).toBe(9);
	expect(getCell(sheet, 1, 0)?.value).toBe(2);
	const total = { value: 35, formula: 'SUM(Jan:Mar!$B$2:$B$3)+Jan!$B$4' };
	const rounded = { value: 5, formula: 'ROUND(Jan!$B$3,2)' };
	putCell(sheet, 0, 0, total);
	putCell(sheet, 1, 0, rounded);

	const saved = await saveWorkbook(book, 'xlsb');
	const reopened = await loadWorkbook(saved, { fileName: 'edited.xlsb' });
	const summary = reopened.sheets[0]!;
	expect(getCell(summary, 0, 0)).toMatchObject(total);
	expect(getCell(summary, 1, 0)).toMatchObject(rounded);
	expect(getCell(summary, 3, 2)?.value).toBe('Unchanged');
});
