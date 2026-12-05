import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { hasNonXml, parseXml } from '../../xml/index';
import { getCell, putCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from './index';

// `excel-control-chars.xlsx` was saved by Excel 16 (scripts/office/xlsx/record-xlsx-control-chars.ps1):
// U+0001 and a literal `_x0041_` in cells, a note, a threaded comment, a data validation, a
// defined name comment, a header, the title property, a chart, a table, a pivot, a hyperlink and a
// sheet name. Excel keeps them as `_xHHHH_` (a literal `_x` as `_x005F_x`) everywhere but in
// DrawingML text, where it drops the control character.
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-control-chars.xlsx')),
	);

const LIT = '_x0041_';

/** Every model string holding a control character or an escape-like `_x`, by path. */
function userStrings(workbook: Workbook): Map<string, string> {
	const out = new Map<string, string>();
	const seen = new WeakSet<object>();
	const walk = (value: unknown, at: string): void => {
		if (typeof value === 'string') {
			if (/[\u0000-\u001f\ud800-\udfff\ufffe\uffff]|_x/.test(value)) out.set(at, value);
			return;
		}
		if (!value || typeof value !== 'object' || seen.has(value) || value instanceof Uint8Array)
			return;
		seen.add(value);
		if (value instanceof Map) {
			for (const [key, item] of value) walk(item, `${at}[${String(key)}]`);
			return;
		}
		for (const [key, item] of Object.entries(value))
			if (key !== 'source' && key !== 'preserved' && !key.endsWith('Xml'))
				walk(item, `${at}.${key}`);
	};
	walk(workbook, 'wb');
	return out;
}

async function xmlParts(bytes: Uint8Array): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(bytes);
	const out = new Map<string, string>();
	for (const [name, entry] of Object.entries(zip.files))
		if (!entry.dir && /\.(xml|rels|vml)$/.test(name)) out.set(name, await entry.async('string'));
	return out;
}

/** Every XML part of a saved package parses and carries no character XML 1.0 forbids. */
async function expectWellFormed(bytes: Uint8Array): Promise<Map<string, string>> {
	const parts = await xmlParts(bytes);
	for (const [name, xml] of parts) {
		expect(hasNonXml(xml), name).toBe(false);
		expect(() => parseXml(xml, { label: name }), name).not.toThrow();
	}
	return parts;
}

describe('characters XML cannot carry (ST_Xstring escapes)', () => {
	it('reads what Excel saved as the text Excel shows', async () => {
		const wb = await loadXlsx(fixture());
		const sheet = wb.sheets[0]!;
		expect(getCell(sheet, 1, 0)?.value).toBe(`a\u0001b\u000bc\u001fd ${LIT} e`);
		expect(getCell(sheet, 3, 0)?.formula).toBe(`"q${LIT}"`);
		expect(sheet.hyperlinks?.[0]?.tooltip).toBe(`tip\u0001 ${LIT}`);
		expect(sheet.dataValidations?.[0]?.prompt).toBe(`in\u0001put ${LIT}`);
		expect(sheet.dataValidations?.[0]?.error).toBe('er\u0001ror');
		expect(sheet.tables?.[0]?.columns[0]?.name).toBe(`co�l ${LIT}`);
		expect(sheet.comments?.map((comment) => comment.text)).toEqual([
			`note\u0001text ${LIT}`,
			`th\u0001read ${LIT}`,
		]);
		expect(sheet.pageSetup?.header).toBe(`&Lhe\u0001ad ${LIT}`);
		expect(sheet.pivotTables?.[0]?.captions?.grandTotal).toBe('gr\u0001and');
		expect(wb.sheets[1]!.name).toBe(`sh\u0001eet ${LIT}`);
		expect(wb.definedNames[0]?.comment).toBe(`co\u0001mment ${LIT}`);
		expect(wb.properties?.title).toBe(`ti\u0001tle ${LIT}`);
		// DrawingML text has no escape: Excel dropped the control character and kept `_x0041_`.
		const chart = sheet.drawings?.[0];
		expect(chart?.kind === 'chart' ? chart.title : undefined).toBe(`chart ${LIT}`);
	});

	it('saves them as Excel does and reads its own file back unchanged', async () => {
		const first = await loadXlsx(fixture());
		const saved = await saveXlsx(first);
		const parts = await expectWellFormed(saved);
		const workbookXml = parts.get('xl/workbook.xml')!;
		expect(workbookXml).toContain('name="sh_x0001_eet _x005F_x0041_"');
		expect(workbookXml).toContain('comment="co_x0001_mment _x005F_x0041_"');
		// Unchanged properties keep Excel's own bytes (it writes the escape's hex in lower case).
		expect(parts.get('docProps/core.xml')).toMatch(/ti_x0001_tle _x005F_x0041_/i);
		const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
		expect(sheetXml).toContain('<f>"q_x005F_x0041_"</f>');
		expect(sheetXml).toContain('prompt="in_x0001_put _x005F_x0041_"');
		expect(sheetXml).toContain('tooltip="tip_x0001_ _x005F_x0041_"');
		const second = await loadXlsx(saved);
		expect(userStrings(second)).toEqual(userStrings(first));
	});

	it('keeps edited text with controls, CR, U+FFFF and lone surrogates well-formed', async () => {
		const wb = await loadXlsx(fixture());
		const sheet = wb.sheets[0]!;
		const nasty = `x\u0000\u0002\r\ufffe\uffff\ud800y\udc00z ${LIT}`;
		putCell(sheet, 7, 0, { value: nasty, styleId: 0 });
		putCell(sheet, 8, 0, { value: null, formula: `"${LIT}"&"_x005F_"`, styleId: 0 });
		wb.sheets[1]!.name = `s\u0002\ud800`;
		wb.definedNames[0]!.comment = nasty;
		sheet.hyperlinks![0]!.tooltip = nasty;
		sheet.dataValidations![0]!.prompt = nasty;
		sheet.comments![0]!.text = nasty;
		sheet.comments![1]!.text = nasty;
		wb.properties = { ...wb.properties, title: nasty, subject: nasty };
		const saved = await saveXlsx(wb);
		await expectWellFormed(saved);
		const back = await loadXlsx(saved);
		const backSheet = back.sheets[0]!;
		expect(getCell(backSheet, 7, 0)?.value).toBe(nasty);
		expect(getCell(backSheet, 8, 0)?.formula).toBe(`"${LIT}"&"_x005F_"`);
		expect(back.sheets[1]!.name).toBe(`s\u0002\ud800`);
		expect(back.definedNames[0]?.comment).toBe(nasty);
		expect(backSheet.hyperlinks?.[0]?.tooltip).toBe(nasty);
		expect(backSheet.dataValidations?.[0]?.prompt).toBe(nasty);
		expect(backSheet.comments?.[0]?.text).toBe(nasty);
		expect(backSheet.comments?.[1]?.text).toBe(nasty);
		expect(back.properties?.title).toBe(nasty);
		expect(back.properties?.subject).toBe(nasty);
	});
});
