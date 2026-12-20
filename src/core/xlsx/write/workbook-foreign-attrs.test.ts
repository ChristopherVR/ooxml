// A kept element whose foreign attributes are declared on the element itself (another suite
// writes `<calcPr xmlns:mc=".." xmlns:hs=".." mc:Ignorable="hs" hs:calcId="904"/>`) must keep those
// namespace declarations through a save, or the saved part has an unbound prefix and no reader
// (this one included) opens the file again.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../../xml/index';
import { loadXlsx } from '../read/index';
import { saveXlsx } from './index';
import { HEAD, R, X, miniPackage, ws } from './mini-package-fixtures';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const VENDOR = 'http://example.com/vendor/spreadsheet/8.0';

const bytes = (calcPr: string) =>
	miniPackage({
		sheets: [{ name: 'Sheet1', xml: ws('<row r="1"><c r="A1"><v>2</v></c></row>') }],
		parts: {
			'xl/workbook.xml': `${HEAD}<workbook xmlns="${X}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>${calcPr}</workbook>`,
		},
	});

async function savedWorkbookXml(source: Uint8Array): Promise<string> {
	const saved = await saveXlsx(await loadXlsx(source));
	return JSZip.loadAsync(saved).then((zip) => zip.file('xl/workbook.xml')!.async('string'));
}

/** Every prefix used on an element or attribute name is declared on that element or an ancestor. */
function unboundPrefixes(xml: string): string[] {
	const doc = parseXml(xml, { label: 'saved workbook' });
	const unbound: string[] = [];
	const walk = (el: Element): void => {
		for (const a of Array.from(el.attributes)) {
			const prefix = a.name.includes(':') ? a.name.split(':')[0]! : '';
			if (prefix && prefix !== 'xmlns' && prefix !== 'xml' && !el.lookupNamespaceURI(prefix))
				unbound.push(a.name);
		}
		for (const child of Array.from(el.childNodes)) if (child.nodeType === 1) walk(child as Element);
	};
	walk(doc.documentElement);
	return unbound;
}

describe('workbook.xml keeps the namespaces of the attributes it keeps', () => {
	it('declares a vendor prefix that calcPr declared on itself', async () => {
		const xml = await savedWorkbookXml(
			await bytes(
				`<calcPr xmlns:mc="${MC}" xmlns:hs="${VENDOR}" mc:Ignorable="hs" hs:calcId="904"/>`,
			),
		);
		expect(unboundPrefixes(xml)).toEqual([]);
		const calc = parseXml(xml, { label: 'saved workbook' }).getElementsByTagName('calcPr')[0]!;
		expect(calc.getAttributeNS(VENDOR, 'calcId')).toBe('904');
		expect(calc.getAttributeNS(MC, 'Ignorable')).toBe('hs');
	});

	it('the saved file opens again', async () => {
		const source = await bytes(
			`<calcPr xmlns:mc="${MC}" xmlns:hs="${VENDOR}" mc:Ignorable="hs" hs:calcId="904"/>`,
		);
		const again = await loadXlsx(await saveXlsx(await loadXlsx(source)));
		expect(again.sheets.map((s) => s.name)).toEqual(['Sheet1']);
	});

	it('writes plain attributes as before', async () => {
		const xml = await savedWorkbookXml(await bytes('<calcPr calcId="124519" concurrentCalc="0"/>'));
		expect(xml).toContain('<calcPr concurrentCalc="0" calcId="124519"/>');
	});

	it.each([
		['sheetPr', `<sheetPr xmlns:hs="${VENDOR}" hs:foo="1"><tabColor rgb="FF0000FF"/></sheetPr>`],
		[
			'pageSetUpPr',
			`<sheetPr><tabColor rgb="FF0000FF"/><pageSetUpPr xmlns:hs="${VENDOR}" hs:bar="2"/></sheetPr>`,
		],
	])('keeps a prefix declared on %s when the tab colour changes', async (_name, sheetPr) => {
		const source = await miniPackage({
			sheets: [{ name: 'Sheet1', xml: ws('<row r="1"><c r="A1"><v>2</v></c></row>', sheetPr) }],
		});
		const wb = await loadXlsx(source);
		wb.sheets[0]!.tabColor = { rgb: 'FFFF0000' };
		const saved = await saveXlsx(wb);
		const sheetXml = await JSZip.loadAsync(saved).then((zip) =>
			zip.file('xl/worksheets/sheet1.xml')!.async('string'),
		);
		expect(unboundPrefixes(sheetXml)).toEqual([]);
		const again = await loadXlsx(saved);
		expect(again.sheets[0]!.tabColor).toEqual({ rgb: 'FFFF0000' });
	});
});
