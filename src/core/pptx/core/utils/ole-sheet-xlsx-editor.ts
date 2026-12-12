/** An embedded spreadsheet uses its workbook order, including after sheet
 * moves and renames. Preview and edit always resolve the same visible tab. */
import type JSZip from 'jszip';
import { quoteChartSheetName } from '../../../chart/workbook/layout';
import { worksheetEntries } from '../../../chart/workbook/parts';
import {
	childNamed,
	childrenNamed,
	worksheetData,
	writeWorksheetCells,
} from '../../../chart/workbook/sheet-cells';
import { cellText, sharedStringTexts, syncWorksheetTables } from '../../../chart/workbook/tables';
import { validateAtomicChartWorkbookWrites } from '../../../chart/workbook/validation';
import { inspectPackageSignatures } from '../../../opc/signature/package';
import { buildXml, elements, parseXml } from '../../../xml/index';
import { MAX_COL, MAX_ROW } from '../../../xlsx/address';
import { keepsDigits } from '../../../xlsx/load/csv-traits';
import { WORKBOOK_TAIL } from '../../../xlsx/workbook-order';
import { formatCellAddress, parseCellAddress } from './chart-xlsx-cellref';
import { openNestedZip } from './zip-open';

export interface OleSheetCell {
	value: string;
	isNumeric: boolean;
}

export interface OleSheetRow {
	cells: OleSheetCell[];
}

export interface OleSheetGrid {
	sheetName: string;
	rows: OleSheetRow[];
}

async function firstSheet(zip: JSZip) {
	const entry = (await worksheetEntries(zip)).find((tab) => tab.visible);
	if (!entry) return;
	const xml = await zip.file(entry.path)?.async('string');
	if (!xml) return;
	const doc = parseXml(xml, { label: 'Embedded worksheet' });
	const data = worksheetData(doc);
	if (data) return { ...entry, doc, data };
}

export async function readOleSheetGrid(
	xlsxBytes: Uint8Array,
	maxRows = 50,
	maxCols = 26,
): Promise<OleSheetGrid | undefined> {
	try {
		if (
			!Number.isSafeInteger(maxRows) ||
			!Number.isSafeInteger(maxCols) ||
			maxRows < 1 ||
			maxCols < 1 ||
			maxRows > MAX_ROW + 1 ||
			maxCols > MAX_COL + 1 ||
			maxRows * maxCols > 1_000_000
		)
			return;
		const zip = await openNestedZip(xlsxBytes);
		const sheet = await firstSheet(zip);
		if (!sheet) return;
		const shared = await sharedStringTexts(zip);
		const rows: OleSheetRow[] = Array.from({ length: maxRows }, () => ({
			cells: Array.from({ length: maxCols }, () => ({ value: '', isNumeric: false })),
		}));
		let used = 1;
		for (const row of childrenNamed(sheet.data, 'row')) {
			for (const cell of childrenNamed(row, 'c')) {
				const at = parseCellAddress(cell.getAttribute('r') ?? '');
				if (!at || at.row >= maxRows || at.col >= maxCols) continue;
				const value = cellText(cell, shared);
				const isNumeric = (cell.getAttribute('t') || 'n') === 'n';
				rows[at.row]!.cells[at.col] = { value, isNumeric };
				if (value) used = Math.max(used, at.row + 1);
			}
		}
		return { sheetName: sheet.name, rows: rows.slice(0, used) };
	} catch {
		return undefined;
	}
}

/** Keep identifiers with leading zeroes and values that would lose digits as text. */
export function numericOleValue(value: string): boolean {
	if (!/^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/u.test(value)) return false;
	const number = Number(value);
	return Number.isFinite(number) && keepsDigits(value, number);
}

async function recalculate(zip: JSZip): Promise<void> {
	const part = 'xl/workbook.xml';
	const file = zip.file(part);
	if (!file) throw new Error('Missing embedded workbook.');
	const doc = parseXml(await file.async('string'), { label: 'Embedded workbook' });
	const root = doc.documentElement;
	if (!root) throw new Error('Missing embedded workbook settings.');
	let calc = childNamed(root, 'calcPr');
	if (calc?.getAttribute('fullCalcOnLoad') === '1') return;
	if (!calc) {
		calc = doc.createElementNS(root.namespaceURI, root.prefix ? `${root.prefix}:calcPr` : 'calcPr');
		const following = elements(root).find((node) => WORKBOOK_TAIL.includes(node.localName));
		root.insertBefore(calc, following ?? null);
	}
	calc.setAttribute('fullCalcOnLoad', '1');
	zip.file(part, buildXml(doc));
}

/** Return the original bytes when an edit could discard a formula, an existing
 * signature or formatting the cell dialog does not represent. */
export async function writeOleSheetCellEdit(
	xlsxBytes: Uint8Array,
	edit: { row: number; col: number; value: string; forceText?: boolean },
): Promise<Uint8Array> {
	try {
		const { row, col, value, forceText } = edit;
		if (
			!Number.isInteger(row) ||
			row < 0 ||
			row > MAX_ROW ||
			!Number.isInteger(col) ||
			col < 0 ||
			col > MAX_COL ||
			value.length > 32767
		)
			return xlsxBytes;
		const zip = await openNestedZip(xlsxBytes);
		const sheet = await firstSheet(zip);
		if (!sheet || (await inspectPackageSignatures(zip)).hasSignatures) return xlsxBytes;
		const ref = formatCellAddress({ row, col });
		const isNumeric = !forceText && numericOleValue(value);
		const paths = new Map([[sheet.name.toLowerCase(), sheet.path]]);
		await validateAtomicChartWorkbookWrites(
			zip,
			paths,
			[
				{
					formula: `${quoteChartSheetName(sheet.name)}!${ref}`,
					isNumeric,
					cellCount: 1,
					cells: [{ index: 0, value }],
				},
			],
			false,
			true,
		);
		const writes = [{ ref, isNumeric, value }];
		const shared = await sharedStringTexts(zip);
		if (!writeWorksheetCells(sheet.doc, writes, shared).length) return xlsxBytes;
		await syncWorksheetTables(zip, sheet.path, sheet.doc, writes, shared);
		zip.file(sheet.path, buildXml(sheet.doc));
		await recalculate(zip);
		return await zip.generateAsync({
			type: 'uint8array',
			compression: 'DEFLATE',
			compressionOptions: { level: 6 },
		});
	} catch {
		return xlsxBytes;
	}
}
