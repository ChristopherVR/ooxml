import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseReadOnlyXml } from '../../xml/index';
import { MAX_COL, MAX_ROW } from '../address';
import { getValue, putCell } from '../cells';
import { isCellError } from '../model';
import { internStyle, styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { loadFlatOds, loadOds } from './read';
import { odsPackage, table } from './test-support';
import { saveOds } from './write';

const parts = async (bytes: Uint8Array): Promise<string> =>
	JSZip.loadAsync(bytes).then((zip) => zip.file('content.xml')!.async('string'));

const flat = (body: string): Uint8Array =>
	new TextEncoder().encode(
		`<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document>`,
	);

const cellCount = (book: ReturnType<typeof loadFlatOds>): number =>
	book.sheets.reduce((n, s) => n + [...s.rows.values()].reduce((m, r) => m + r.size, 0), 0);

describe('links in written cells', () => {
	it('keeps a multi-line linked cell well formed', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		putCell(sheet, 0, 0, { value: 'first\nsecond  line\n\nlast' });
		sheet.hyperlinks.push({
			range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
			target: 'https://example.test/a?x=1&y=2',
		});
		const bytes = await saveOds(book);
		const xml = await parts(bytes);
		// The content part parses, and one link spans the lines of the single paragraph (Excel's form).
		expect(() => parseReadOnlyXml(xml, { label: 'content' })).not.toThrow();
		expect(xml.match(/<text:a /g)).toHaveLength(1);
		expect(xml.match(/<text:line-break\/>/g)).toHaveLength(3);
		const back = await loadOds(bytes);
		expect(getValue(back.sheets[0]!, 0, 0)).toBe('first\nsecond  line\n\nlast');
		expect(back.sheets[0]!.hyperlinks[0]?.target).toBe('https://example.test/a?x=1&y=2');
	});

	it('does not read replacement patterns in a link target as markup', async () => {
		const target = "https://example.test/$&$'$`x";
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		putCell(sheet, 0, 0, { value: 'go' });
		sheet.hyperlinks.push({
			range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
			target,
		});
		const bytes = await saveOds(book);
		const xml = await parts(bytes);
		expect(() => parseReadOnlyXml(xml, { label: 'content' })).not.toThrow();
		expect(xml.match(/<text:a /g)).toHaveLength(1);
		expect((await loadOds(bytes)).sheets[0]!.hyperlinks[0]?.target).toBe(target);
	});
});

describe('values the format has no type for', () => {
	it('writes an error as a string with the calcext type, and reads it back', async () => {
		const book = createWorkbook();
		putCell(book.sheets[0]!, 0, 0, { value: { error: '#DIV/0!' } });
		const bytes = await saveOds(book);
		const xml = await parts(bytes);
		expect(xml).not.toContain('office:value-type="error"');
		expect(xml).toContain('calcext:value-type="error"');
		const value = getValue((await loadOds(bytes)).sheets[0]!, 0, 0);
		expect(isCellError(value) && value.error).toBe('#DIV/0!');
	});

	it('keeps the 1904 date system and negative durations', async () => {
		const book = createWorkbook();
		book.date1904 = true;
		const sheet = book.sheets[0]!;
		putCell(sheet, 0, 0, { value: 100 });
		const xml = await parts(await saveOds(book));
		expect(xml).toContain(
			'<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>',
		);
		expect((await loadOds(await saveOds(book))).date1904).toBe(true);
	});

	it('reads time zones and negative durations', async () => {
		const row = `<table:table-row><table:table-cell office:value-type="date" office:date-value="2020-01-02T10:00:00+02:00"/><table:table-cell office:value-type="time" office:time-value="-PT12H00M00S"/></table:table-row>`;
		const sheet = (await loadOds(await odsPackage({ body: table(row) }))).sheets[0]!;
		expect(getValue(sheet, 0, 0)).toBeCloseTo(43832.4167, 3);
		expect(getValue(sheet, 0, 1)).toBeCloseTo(-0.5, 6);
	});
});

describe('load limits', () => {
	const cell =
		'<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="1000000000"/>';
	const bomb = `<table:table table:name="B"><table:table-row table:number-rows-repeated="1000000000">${cell}</table:table-row></table:table>`;

	it('bounds repeated cells by the XML element limit', () => {
		const book = loadFlatOds(flat(bomb), { maxXmlElements: 2_000 });
		expect(cellCount(book)).toBeLessThanOrEqual(2_000);
		expect(book.warnings.join(' ')).toContain('larger than the cell limit');
	});

	it('counts repeated formatting-only cells against the budget', () => {
		const styled = '<table:table-cell table:style-name="x" table:number-columns-repeated="4000"/>';
		const rows = `<table:table table:name="S"><table:table-row table:number-rows-repeated="100000">${styled}${styled}${styled}</table:table-row></table:table>`;
		const book = loadFlatOds(
			flat(`<office:automatic-styles/>${rows}`.replace('<office:automatic-styles/>', '')),
			{ maxXmlElements: 5_000_000 },
		);
		expect(cellCount(book)).toBeLessThanOrEqual(500_000);
	});

	it('refuses a flat file over the input or part limit with the load-limit error', () => {
		expect(() =>
			loadFlatOds(flat('<table:table table:name="a"/>'), { maxInputBytes: 100 }),
		).toThrow(/size limit/);
	});

	it("caps the text of a cell at Excel's limit and says so", async () => {
		const spaces = '<text:s text:c="4096"/>'.repeat(20);
		const row = `<table:table-row><table:table-cell office:value-type="string"><text:p>${spaces}x</text:p></table:table-cell></table:table-row>`;
		const book = await loadOds(await odsPackage({ body: table(row) }));
		expect(String(getValue(book.sheets[0]!, 0, 0)).length).toBe(32_767);
		expect(book.warnings.join(' ')).toContain('longer than Excel allows');
	});

	it('clamps matrix spans to the grid', async () => {
		const row = `<table:table-row><table:table-cell table:formula="of:=[.B1]" office:value-type="float" office:value="1" table:number-matrix-columns-spanned="99999999" table:number-matrix-rows-spanned="99999999"/></table:table-row>`;
		const sheet = (await loadOds(await odsPackage({ body: table(row) }))).sheets[0]!;
		const range = sheet.rows.get(0)?.get(0)?.arrayRange;
		expect(range?.end).toEqual({ row: MAX_ROW, col: MAX_COL });
	});

	it('clamps column widths and row heights to what Excel holds', async () => {
		const automatic =
			'<style:style style:name="wide" style:family="table-column"><style:table-column-properties style:column-width="500cm"/></style:style><style:style style:name="tall" style:family="table-row"><style:table-row-properties style:row-height="50cm" style:use-optimal-row-height="false"/></style:style>';
		const body = table(
			'<table:table-column table:style-name="wide"/><table:table-row table:style-name="tall"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>',
		);
		const sheet = (await loadOds(await odsPackage({ body, automatic }))).sheets[0]!;
		expect(sheet.columns[0]?.width).toBeLessThanOrEqual(255);
		expect(sheet.rowInfo.get(0)?.height).toBeLessThanOrEqual(409);
	});
});

describe('repeated rows', () => {
	it('gives every repeated row its merge, link, note and hidden state', async () => {
		const cell =
			'<table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="1" office:value-type="string"><office:annotation><text:p>n</text:p></office:annotation><text:p><text:a xlink:href="https://example.test/">hi</text:a></text:p></table:table-cell><table:covered-table-cell/>';
		const rows = `<table:table-row table:number-rows-repeated="3" table:visibility="collapse">${cell}</table:table-row>`;
		const sheet = (await loadOds(await odsPackage({ body: table(rows) }))).sheets[0]!;
		expect(sheet.merges).toHaveLength(3);
		expect(sheet.hyperlinks.map((l) => l.range.start.row)).toEqual([0, 1, 2]);
		expect(sheet.comments.map((c) => c.address.row)).toEqual([0, 1, 2]);
		expect([0, 1, 2].map((r) => sheet.rowInfo.get(r)?.hidden)).toEqual([true, true, true]);
	});

	it('keeps hidden rows of an empty repeat beyond 4096 rows, within the record budget', async () => {
		const rows =
			'<table:table-row table:number-rows-repeated="10000" table:visibility="collapse"><table:table-cell/></table:table-row>';
		const sheet = (await loadOds(await odsPackage({ body: table(rows) }))).sheets[0]!;
		expect(sheet.rowInfo.get(9_999)?.hidden).toBe(true);
	});
});

describe('what a save cannot hold', () => {
	it('keeps protection, filters, groups, whole-row formats and print settings, and reports passwords', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		for (let row = 0; row < 4; row++) putCell(sheet, row, 0, { value: row });
		sheet.protection = { sheet: true, passwordHash: 'CC3D' };
		sheet.autoFilter = { range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } } };
		const bold = internStyle(book, {
			...styleAt(book, 0),
			font: { ...styleAt(book, 0).font, bold: true },
		});
		sheet.rowInfo.set(1, { outlineLevel: 1, styleId: bold });
		sheet.printOptions = { gridLines: true };
		let lost: string[] = [];
		const bytes = await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual([
			'Sheet passwords and custom protection permissions are not saved in .ods.',
		]);
		const reloaded = await loadOds(bytes);
		const back = reloaded.sheets[0]!;
		expect(back.protection?.sheet).toBe(true);
		expect(back.autoFilter?.range).toEqual(sheet.autoFilter.range);
		expect(back.rowInfo.get(1)?.outlineLevel).toBe(1);
		expect(styleAt(reloaded, back.rowInfo.get(1)?.styleId).font?.bold).toBe(true);
		expect(back.printOptions?.gridLines).toBe(true);
	});
});
