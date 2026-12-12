import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	controlPreviewDataUrl,
	createEditSession,
	loadXlsx,
	saveXlsx,
	type FormControlObject,
	type Workbook,
} from '../index';
import { exportXlsxPdf } from '../pdf-export/index';

// Excel 16 through COM (`__fixtures__/generate-excel-sheet-views.ps1`): sheet "Views" with an
// ActiveX command button and check box, a second window (two sheetView elements, zoom 85 in the
// second) and a named sheet view "Mine".
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-sheet-views.xlsx')),
	);
const part = async (bytes: Uint8Array, name: string) =>
	(await JSZip.loadAsync(bytes)).file(name)?.async('string');
const activeX = (book: Workbook) =>
	book.sheets[0]!.drawings.filter(
		(d): d is FormControlObject => d.kind === 'formControl' && d.activeX !== undefined,
	);

describe('extra sheet views', () => {
	it('reads the view of each further window', async () => {
		const book = await loadXlsx(fixture());
		expect(book.sheets[0]!.view.zoom).toBe(100);
		expect(book.sheets[0]!.windowViews).toMatchObject([
			{ workbookViewId: 1, tabSelected: true, view: { zoom: 85 } },
		]);
	});

	it('keeps the other windows when the first view changes', async () => {
		const book = await loadXlsx(fixture());
		createEditSession(book).setSheetView(0, { zoom: 130 });
		const sheet = await part(await saveXlsx(book), 'xl/worksheets/sheet1.xml');
		const views = /<sheetViews>([\s\S]*)<\/sheetViews>/.exec(sheet ?? '')?.[1] ?? '';
		const each = views.match(/<sheetView\b[^>]*>/g) ?? [];
		expect(each).toHaveLength(2);
		expect(each[0]).toMatch(/zoomScale="130"/);
		expect(each[0]).toMatch(/workbookViewId="0"/);
		expect(each[1]).toMatch(/zoomScale="85"/);
		expect(each[1]).toMatch(/workbookViewId="1"/);
	});

	it('writes a changed window view from the model', async () => {
		const book = await loadXlsx(fixture());
		const window = book.sheets[0]!.windowViews![0]!;
		window.view = { ...window.view, zoom: 60, showGridLines: false };
		const again = await loadXlsx(await saveXlsx(book));
		expect(again.sheets[0]!.windowViews?.[0]).toMatchObject({
			workbookViewId: 1,
			view: { zoom: 60, showGridLines: false },
		});
		expect(again.sheets[0]!.view.zoom).toBe(100);
	});

	it('does not carry a window selection into a duplicated sheet, and copies named views anew', async () => {
		const book = await loadXlsx(fixture());
		const copy = createEditSession(book).duplicateSheet(0);
		expect(book.sheets[copy]!.windowViews?.[0]?.tabSelected).toBeUndefined();
		// The copy gets its own named views: same name and filters, a new identity and no source XML.
		const [original] = book.sheets[0]!.namedSheetViews!;
		const views = book.sheets[copy]!.namedSheetViews!;
		expect(views).toHaveLength(1);
		expect(views[0]).toMatchObject({ name: 'Mine', filters: [] });
		expect(views[0]!.id).toMatch(/^\{[0-9A-F-]{36}\}$/);
		expect(views[0]!.id).not.toBe(original!.id);
		expect(views[0]!.sourceXml).toBeUndefined();
		expect(book.sheets[copy]!.namedViewsChanged).toBe(true);
	});
});

describe('named sheet views', () => {
	it('lists the names and keeps the part', async () => {
		const book = await loadXlsx(fixture());
		expect(book.sheets[0]!.namedSheetViews).toEqual([
			{
				id: '{E382966E-0064-44D5-86D2-881DF31BCD70}',
				name: 'Mine',
				filters: [],
				sourceXml:
					'<namedSheetView name="Mine" id="{E382966E-0064-44D5-86D2-881DF31BCD70}" xmlns="http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews"/>',
			},
		]);
		const saved = await saveXlsx(book);
		expect(await part(saved, 'xl/namedSheetViews/namedSheetView1.xml')).toBe(
			await part(fixture(), 'xl/namedSheetViews/namedSheetView1.xml'),
		);
		expect(await part(saved, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain(
			'relationships/namedSheetView',
		);
		expect((await loadXlsx(saved)).sheets[0]!.namedSheetViews?.[0]?.name).toBe('Mine');
	});
});

describe('ActiveX controls', () => {
	it('are recognised by their part, with their class and preview picture', async () => {
		const controls = activeX(await loadXlsx(fixture()));
		expect(controls.map((c) => [c.name, c.activeX?.classId, c.preview?.partName])).toEqual([
			['RunButton', '{D7053240-CE69-11CD-A777-00DD01143C57}', 'xl/media/image2.emf'],
			['DoneBox', '{8BD21D40-EC42-11CE-9E0D-00AA006002F3}', 'xl/media/image1.emf'],
		]);
		expect(controls.every((c) => c.controlType === 'other' && c.partName === undefined)).toBe(true);
	});

	it('are decided by the parsed root namespace, not text that mentions it', async () => {
		const zip = await JSZip.loadAsync(fixture());
		const ns = 'http://schemas.microsoft.com/office/2006/activeX';
		zip.file(
			'xl/activeX/activeX1.xml',
			`<ax:ocx xmlns:ax="https://a.test/${ns}" ax:classid="{X}"><note>${ns}</note></ax:ocx>`,
		);
		const book = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(activeX(book).map((c) => c.name)).toEqual(['RunButton']);
	});

	it('draw their EMF preview as a picture', async () => {
		const book = await loadXlsx(fixture());
		const control = activeX(book)[0]!;
		const bytes = book.source!.parts.get(control.preview!.partName)!;
		const url = await controlPreviewDataUrl(control.preview!.partName, bytes, 200, 60);
		expect(url).toMatch(/^data:image\/png;base64,/);
	});

	it('are kept verbatim, with their binary persistence, through a save', async () => {
		const saved = await saveXlsx(await loadXlsx(fixture()));
		for (const name of [
			'xl/activeX/activeX1.xml',
			'xl/activeX/activeX1.bin',
			'xl/activeX/activeX2.bin',
			'xl/media/image1.emf',
		])
			expect((await JSZip.loadAsync(saved)).file(name)).not.toBeNull();
		const sheet = (await part(saved, 'xl/worksheets/sheet1.xml')) ?? '';
		expect(sheet.match(/<control shapeId="102[56]"/g)).toHaveLength(4);
		expect(activeX(await loadXlsx(saved))).toHaveLength(2);
	});

	it('print as their preview picture', async () => {
		const book = await loadXlsx(fixture());
		const { bytes, report } = await exportXlsxPdf(book);
		const text = new TextDecoder('latin1').decode(bytes);
		expect(text).toMatch(/\/Subtype\s*\/Image/);
		expect(report.omitted).toEqual([]);
	});
});
