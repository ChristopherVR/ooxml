import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS, elements, parseXml, type XmlElement } from '../../xml/index';
import { putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { loadXlsx } from './load';
import { readSheetData, type CellContext } from './sheet-data';
import { readFastSheetRows } from './sheet-data-fast';
import { splitSheetData } from './sheet-data-source';

const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';

const context = (warnings: string[]): CellContext => ({
	sharedStrings: [
		{ text: 'plain' },
		{ text: 'rich', runs: [{ text: 'ri', font: { bold: true } }, { text: 'ch' }] },
		{ text: 'kana', phonetic: { runs: [{ text: 'カナ', sb: 0, eb: 4 }] } },
	],
	xfMap: [0, 3, 0, 7],
	date1904: false,
	palette: undefined,
	dynamicCells: new Set([1]),
	warn: (message) => warnings.push(message),
});

const worksheet = (rows: string) =>
	`<worksheet xmlns="${NS.x}" xmlns:x14ac="${X14AC}"><sheetData>${rows}</sheetData></worksheet>`;

/** The cell data read through the DOM, the light reader alone and the scan, which must agree. */
function readAllWays(rows: string) {
	const xml = worksheet(rows);
	const split = splitSheetData(xml);
	if (!split?.plain) throw new Error('expected the scan to apply');
	const read = (items: Iterable<XmlElement>, plain?: typeof split.plain) => {
		const warnings: string[] = [];
		const sheet = createWorkbook().sheets[0]!;
		readSheetData(context(warnings), items, sheet, plain);
		return { rows: sheet.rows, rowInfo: sheet.rowInfo, dataTables: sheet.dataTables, warnings };
	};
	const data = elements(parseXml(xml).documentElement).find((n) => n.localName === 'sheetData')!;
	return {
		dom: read(elements(data)),
		lite: read(split.rows),
		scan: read(split.rows, split.plain),
		plain: split.plain,
	};
}

/** The rows (as written) that the scan leaves to the XML reader. */
function slowRows(rows: string): string[] {
	const { plain } = readAllWays(rows);
	const slow: string[] = [];
	const stop = readFastSheetRows(plain.data, context([]), plain.namespaces, {
		row: () => undefined,
		formula: () => undefined,
		slow: (start, end) => slow.push(plain.data.slice(start, end)),
	});
	if (stop < plain.data.trimEnd().length) slow.push(`rest:${plain.data.slice(stop)}`);
	return slow;
}

// Rows the scan reads itself: Excel's row attributes in its order and others, formulas with
// entities, shared formulas, formula strings, errors, booleans, rich and phonetic strings.
const FAST = [
	'<row r="1" spans="1:6" s="1" customFormat="1" ht="20.25" customHeight="1" x14ac:dyDescent="0.25">',
	'<c r="A1" s="1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c>',
	'<c r="D1" s="3"/><c r="E1" s="2"/><c r="F1"/></row>',
	'<row r="2" hidden="1" outlineLevel="2" collapsed="true" thickTop="1" thickBot="0">',
	'<c r="A2"><f>SUM(B2:C2)&amp;"&lt;x&gt;"</f><v>3</v></c><c r="B2"><v> 1 </v></c>',
	'<c r="C2" t="str"><f>"a"&amp;"b"</f><v>ab_x000A_</v></c><c r="D2" t="e"><v> #N/A </v></c>',
	'<c r="E2" t="e"><v>#BOGUS</v></c><c r="F2" t="b"><v>TRUE</v></c><c r="G2" t="b"><v>0</v></c></row>',
	'<row r="3"><c r="A3" s="2"><f t="shared" ref="A3:B5" si="0">B3*2</f><v>2</v></c>',
	'<c r="B3"><f t="shared" si="0"/><v>4</v></c><c r="C3"><f ca="1">_xlfn.CONCAT("a","b")</f><v>0</v></c>',
	'<c r="D3"><f>  </f><v>5</v></c><c r="E3"><f t="shared" si="9"/><v>6</v></c></row>',
	'<row r="4" ht="abc" customHeight="0" outlineLevel="0"/>',
	'<row r="5" spans="1:2"><c r="A5"><f t="shared" si="0"/></c><c r="B5" t="n"><v></v></c></row>',
	'<row r="6"><c r="A6"><v>1e400</v></c><c r="B6"><v>0x1A</v></c><c r="C6" t="str"><v/></c>',
	'<c r="D6" t="s"><v>99</v></c></row>',
];

// Rows the scan leaves to the XML reader, each alone: a formula array, a dynamic array, a
// data table, an inline string, a cell without a reference, a moved cell, an unknown attribute.
const SLOW = [
	'<row r="10"><c r="A10"><f t="array" ref="A10:A11">B10:B11</f><v>1</v></c></row>',
	'<row r="12"><c r="A12" cm="1"><f t="array" ref="A12:A13">SEQUENCE(2)</f><v>1</v></c></row>',
	'<row r="14"><c r="A14"><f t="dataTable" ref="A14:B15" dt2D="1" r1="C1" r2="C2"/></c></row>',
	'<row r="16"><c r="A16" t="inlineStr"><is><t>inline</t></is></c></row>',
	'<row r="17"><c><f t="shared" si="0"/><v>8</v></c></row>',
	'<row r="18"><c r="A19"><v>1</v></c></row>',
	'<row r="20" foo="1"><c r="A20"><v>1</v></c></row>',
	'<row r=\'21\'><c r="A21"><v>1</v></c></row>',
	'<row r="22"><c r="A22" t="d"><v>2024-01-02</v></c></row>',
];

describe('readFastSheetRows', () => {
	it('reads every shape exactly as the XML readers do', () => {
		const rows = [
			...FAST,
			...SLOW,
			...FAST.map((row) =>
				row.replace(/r="(\w*?)(\d+)"/g, (_, c, n) => `r="${c}${Number(n) + 30}"`),
			),
		].join('\n');
		const { dom, lite, scan } = readAllWays(rows);
		expect(lite).toEqual(dom);
		expect(scan).toEqual(dom);
		expect(scan.rows.size).toBeGreaterThan(10);
	});

	it('scans common rows itself and hands each unusual row to the XML reader alone', () => {
		const rows = [...FAST, ...SLOW, ...FAST.slice(0, 3)].join('');
		// The missing shared string (D6) is left to the XML reader, which warns about it.
		expect(slowRows(rows)).toEqual([FAST.slice(-2).join(''), ...SLOW]);
	});

	it('stops where a row cannot be cut safely, and the XML reader takes the rest', () => {
		const rows = [
			FAST.slice(0, 3).join(''),
			'<row r="9"><!-- note --><c r="A9"><v>1</v></c></row>',
			FAST.slice(3, 7).join(''),
		].join('');
		expect(slowRows(rows)).toEqual([`rest:${rows.slice(FAST.slice(0, 3).join('').length)}`]);
		const { dom, scan } = readAllWays(rows);
		expect(scan).toEqual(dom);
	});

	it('keeps the light reader for a row with a prefix nobody declared', () => {
		const xml = `<worksheet xmlns="${NS.x}"><sheetData><row r="1" x14ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`;
		const plain = splitSheetData(xml)!.plain!;
		const slow: number[] = [];
		readFastSheetRows(plain.data, context([]), plain.namespaces, {
			row: () => undefined,
			formula: () => undefined,
			slow: (start) => slow.push(start),
		});
		expect(slow).toEqual([0]);
	});

	it('round-trips a workbook whose rows took the scan', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let row = 0; row < 50; row++) {
			putCell(sheet, row, 0, { value: `label ${row % 7}` });
			putCell(sheet, row, 1, { value: row * 1.5 });
		}
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const part = 'xl/worksheets/sheet1.xml';
		const xml = (await zip.file(part)!.async('string')).replace(
			/<sheetData>[^]*<\/sheetData>/,
			`<sheetData>${FAST.slice(0, 10).join('').replaceAll(' x14ac:dyDescent="0.25"', '')}</sheetData>`,
		);
		zip.file(part, xml);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const first = await loadXlsx(bytes);
		const second = await loadXlsx(await saveXlsx(first));
		const cells = (w: typeof first) => w.sheets[0]!.rows;
		expect(cells(second)).toEqual(cells(first));
		expect(second.sheets[0]!.rowInfo).toEqual(first.sheets[0]!.rowInfo);
		expect(first.sheets[0]!.rows.get(2)?.get(1)?.formula).toBe('C3*2');
		expect(first.sheets[0]!.rows.get(1)?.get(0)?.formula).toBe('SUM(B2:C2)&"<x>"');
	});
});
