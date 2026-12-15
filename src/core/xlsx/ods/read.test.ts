import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { getValue } from '../cells';
import { isCellError } from '../model';
import { styleAt } from '../styles';
import { loadFlatOds, loadOds } from './read';
import { contentXml, odsPackage, table } from './test-support';

const fixture = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`../__fixtures__/ods/${name}`, import.meta.url)));

describe('Excel-saved .ods', () => {
	it('reads sheets, typed values, formulas, styles and names saved by Excel', async () => {
		const book = await loadOds(fixture('excel-features.ods'));
		expect(book.format).toBe('ods');
		expect(book.sheets.map((s) => s.name)).toEqual(['Data', 'Notes']);
		const data = book.sheets[0]!;
		expect(getValue(data, 0, 0)).toBe('Item');
		expect(getValue(data, 1, 1)).toBe(3);
		expect(getValue(data, 1, 2)).toBe(1.25);
		expect(getValue(data, 1, 4)).toBe(46000);
		expect(getValue(data, 1, 5)).toBe(true);
		expect(getValue(data, 2, 0)).toBe('Pear\nHalf');
		expect(getValue(data, 3, 0)).toBe('Plum  spaced');
		expect(data.rows.get(1)?.get(3)?.formula).toBe('B2*C2');
		expect(data.rows.get(5)?.get(3)?.formula).toBe('SUM(D2:D4)');
		expect(data.rows.get(7)?.get(3)?.formula).toBe('Notes!A1*2');
		expect(data.rows.get(8)?.get(3)?.formula).toBe('VLOOKUP("Pear",A2:C4,3,FALSE)');
		const na = getValue(data, 8, 3);
		expect(isCellError(na) && na.error).toBe('#N/A');
		expect(styleAt(book, data.rows.get(1)?.get(2)?.styleId).numFmt).toBe('$#,##0.00');
		expect(styleAt(book, data.rows.get(1)?.get(3)?.styleId).numFmt).toBe('0.0%');
		expect(styleAt(book, data.rows.get(1)?.get(4)?.styleId).numFmt).toBe('yyyy-mm-dd');
		const header = styleAt(book, data.rows.get(0)?.get(0)?.styleId);
		expect(header.font.bold).toBe(true);
		expect(header.fill).toMatchObject({ pattern: 'solid', fgColor: { rgb: 'FFFFC000' } });
		const apple = styleAt(book, data.rows.get(1)?.get(0)?.styleId);
		expect(apple.font).toMatchObject({
			italic: true,
			underline: 'single',
			color: { rgb: 'FFFF0000' },
		});
		expect(styleAt(book, data.rows.get(2)?.get(0)?.styleId).alignment?.wrapText).toBe(true);
		expect(styleAt(book, data.rows.get(3)?.get(1)?.styleId).border.bottom?.style).toBe('thick');
		expect(data.merges).toEqual([
			{ start: { row: 11, col: 0 }, end: { row: 11, col: 2 } },
			{ start: { row: 12, col: 0 }, end: { row: 13, col: 0 } },
		]);
		expect(data.rowInfo.get(2)).toMatchObject({ height: 30, customHeight: true });
		expect(data.rowInfo.get(4)?.hidden).toBe(true);
		expect(data.columns.find((c) => c.min === 6)?.hidden).toBe(true);
		expect(data.columns.find((c) => c.min === 0)?.width).toBeGreaterThan(18);
		expect(data.comments).toEqual([
			{ address: { row: 1, col: 0 }, author: 'Alice Example', text: 'Check this' },
		]);
		expect(book.definedNames).toEqual([{ name: 'Totals', formula: 'Data!$D$2:$D$4' }]);
		expect(book.properties.creator).toBe('Christopher van Rooyen');
		// The 16,384 empty repeated cells and the million trailing rows Excel writes are not stored.
		expect(data.rows.size).toBeLessThan(20);
		expect(book.warnings).toEqual([]);
	});

	it('keeps the number format and normal style of the Default style', async () => {
		const book = await loadOds(fixture('excel-features.ods'));
		expect(book.styles[0]?.font).toMatchObject({ name: 'Aptos Narrow', size: 11 });
	});
});

describe('values', () => {
	// All cells of one row.
	const cell = (attrs: string, text = '') =>
		`<table:table-cell ${attrs}>${text}</table:table-cell>`;
	const row = (cells: string) => `<table:table-row>${cells}</table:table-row>`;
	const read = async (rows: string, automatic?: string) =>
		(await loadOds(await odsPackage({ body: table(rows), ...(automatic ? { automatic } : {}) })))
			.sheets[0]!;

	it('reads every value type', async () => {
		const sheet = await read(
			row(
				cell('office:value-type="float" office:value="1.5"') +
					cell('office:value-type="percentage" office:value="0.25"') +
					cell('office:value-type="currency" office:value="9" office:currency="USD"') +
					cell('office:value-type="date" office:date-value="2020-02-29"') +
					cell('office:value-type="date" office:date-value="1900-03-01T12:00:00"') +
					cell('office:value-type="time" office:time-value="PT12H30M00S"') +
					cell('office:value-type="boolean" office:boolean-value="false"') +
					cell(
						'office:value-type="string"',
						'<text:p>a<text:s text:c="2"/>b<text:tab/>c<text:line-break/>d</text:p><text:p>e</text:p>',
					) +
					cell('office:value-type="string" office:string-value="from attr"') +
					cell('office:value-type="float" office:value="abc"'),
			),
		);
		const values = [...(sheet.rows.get(0)?.values() ?? [])].map((c) => c.value);
		expect(values).toEqual([
			1.5,
			0.25,
			9,
			43890,
			61.5,
			0.5208333333333334,
			false,
			'a  b\tc\nd\ne',
			'from attr',
		]);
	});

	it('reads dates as serial numbers with a date format when the style has none', async () => {
		const sheet = await read(row(cell('office:value-type="date" office:date-value="2020-02-29"')));
		expect(sheet.rows.get(0)?.get(0)?.styleId).toBeGreaterThan(0);
	});

	it('reads text with spans and links', async () => {
		const sheet = await read(
			row(
				cell(
					'office:value-type="string"',
					'<text:p><text:span text:style-name="T1">bold</text:span> <text:a xlink:href="https://example.com/">link</text:a></text:p>',
				),
			),
		);
		expect(getValue(sheet, 0, 0)).toBe('bold link');
		expect(sheet.hyperlinks).toEqual([
			{
				range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
				target: 'https://example.com/',
			},
		]);
	});

	it('refuses a script link', async () => {
		const sheet = await read(
			row(
				cell(
					'office:value-type="string"',
					'<text:p><text:a xlink:href="javascript:alert(1)">x</text:a></text:p>',
				),
			),
		);
		expect(sheet.hyperlinks).toEqual([]);
	});
});

describe('formulas', () => {
	const formulaOf = async (of: string) => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					`<table:table-row><table:table-cell table:formula="${of}" office:value-type="float" office:value="7"/></table:table-row>`,
				),
			}),
		);
		return book.sheets[0]!.rows.get(0)?.get(0);
	};

	it('converts OpenFormula to Excel syntax', async () => {
		expect((await formulaOf('of:=SUM([.A1:.B2];[$Other.$C$3])'))?.formula).toBe(
			'SUM(A1:B2,Other!$C$3)',
		);
		expect((await formulaOf("of:=[$'My Sheet'.A1]+1"))?.formula).toBe("'My Sheet'!A1+1");
		expect((await formulaOf('of:=COM.MICROSOFT.XLOOKUP(1;[.A:.A];[.B:.B])'))?.formula).toBe(
			'XLOOKUP(1,A:A,B:B)',
		);
		expect((await formulaOf('of:=$$Rate*2'))?.formula).toBe('Rate*2');
		expect((await formulaOf('of:=SUM({1;2|3;4})'))?.formula).toBe('SUM({1,2;3,4})');
		expect((await formulaOf('of:=IF([.A1]=&quot;a;b&quot;;&quot;x&quot;;1)'))?.formula).toBe(
			'IF(A1="a;b","x",1)',
		);
	});

	it('keeps the value of a formula it cannot read and says so', async () => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					'<table:table-row><table:table-cell table:formula="oooc:=[1' +
						'" office:value-type="float" office:value="7"/></table:table-row>',
				),
			}),
		);
		const cell = book.sheets[0]!.rows.get(0)?.get(0);
		expect(cell?.value).toBe(7);
		expect(cell?.formula).toBeUndefined();
		expect(book.warnings.join(' ')).toContain('formulas could not be converted');
	});

	it('reads an array formula range', async () => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					'<table:table-row><table:table-cell table:formula="of:=[.A1:.A2]*2" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="2" office:value-type="float" office:value="2"/></table:table-row>',
				),
			}),
		);
		expect(book.sheets[0]!.rows.get(0)?.get(0)?.arrayRange).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 1, col: 0 },
		});
	});
});

describe('structure', () => {
	it('reads hidden sheets, grouped rows and covered cells', async () => {
		const book = await loadOds(
			await odsPackage({
				automatic:
					'<style:style style:name="ta2" style:family="table"><style:table-properties table:display="false" table:tab-color="#FF0000"/></style:style>',
				body:
					table('<table:table-row><table:table-cell/></table:table-row>', 'A') +
					table(
						'<table:table-row-group><table:table-row><table:table-cell office:value-type="float" office:value="1" table:number-columns-spanned="2"/><table:covered-table-cell/></table:table-row></table:table-row-group>',
						'B',
						' table:style-name="ta2"',
					),
			}),
		);
		const b = book.sheets[1]!;
		expect(b.state).toBe('hidden');
		expect(b.tabColor).toEqual({ rgb: 'FFFF0000' });
		expect(b.rowInfo.get(0)?.outlineLevel).toBe(1);
		expect(b.merges).toEqual([{ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }]);
	});

	it('reads frozen panes, the active sheet and the grid from settings.xml', async () => {
		const item = (name: string, type: string, value: string) =>
			`<config:config-item config:name="${name}" config:type="${type}">${value}</config:config-item>`;
		const book = await loadOds(
			await odsPackage({
				body:
					table('<table:table-row><table:table-cell/></table:table-row>', 'A') +
					table('<table:table-row><table:table-cell/></table:table-row>', 'B'),
				settings: `<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ActiveTable', 'string', 'B')}${item('ShowGrid', 'boolean', 'false')}<config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="B">${item('HorizontalSplitMode', 'short', '2')}${item('VerticalSplitMode', 'short', '2')}${item('HorizontalSplitPosition', 'int', '2')}${item('VerticalSplitPosition', 'int', '3')}${item('ZoomValue', 'int', '150')}</config:config-item-map-entry></config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>`,
			}),
		);
		expect(book.activeSheet).toBe(1);
		expect(book.sheets[1]!.view.freeze).toEqual({ rows: 3, cols: 2 });
		expect(book.sheets[1]!.view.zoom).toBe(150);
		expect(book.sheets[0]!.view.showGridLines).toBe(true);
	});

	it('reads the named ranges and expressions of a book and of a sheet', async () => {
		const book = await loadOds(
			await odsPackage({
				body:
					table(
						'<table:table-row><table:table-cell/></table:table-row><table:named-expressions><table:named-range table:name="Local" table:cell-range-address="A.$B$1:A.$B$3"/></table:named-expressions>',
						'A',
					) +
					'<table:named-expressions><table:named-expression table:name="Pi2" table:expression="of:=3.14*2"/><table:named-expression table:name="Bad" table:expression="of:=[bad"/></table:named-expressions>',
			}),
		);
		expect(book.definedNames).toEqual([
			{ name: 'Local', formula: 'A!$B$1:$B$3', localSheet: 0 },
			{ name: 'Pi2', formula: '3.14*2' },
		]);
		expect(book.warnings.join(' ')).toContain('"Bad"');
	});

	it('warns about what it does not import', async () => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					'<table:content-validations/><calcext:conditional-formats xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"/><x:conditional-formats xmlns:x="urn:example:unknown"/><table:shapes/><table:table-row><table:table-cell/></table:table-row>',
				),
			}),
		);
		// calcext conditional formats are read; only an unknown dialect is reported.
		expect(book.warnings).toEqual([
			'Data validation was not imported.',
			'Conditional formatting was not imported.',
			'Drawings, charts and images were not imported.',
		]);
	});

	it('resolves number styles into Excel formats', async () => {
		const book = await loadOds(
			await odsPackage({
				styles:
					'<number:number-style style:name="N1"><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
					'<number:number-style style:name="N2"><number:scientific-number number:decimal-places="2" number:min-integer-digits="1" number:min-exponent-digits="2" number:forced-exponent-sign="true"/></number:number-style>' +
					'<number:time-style style:name="N3" number:truncate-on-overflow="false"><number:hours/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>' +
					'<number:date-style style:name="N4"><number:day-of-week number:style="long"/><number:text>, </number:text><number:month number:style="long" number:textual="true"/><number:text> </number:text><number:day/><number:text>, </number:text><number:year number:style="long"/></number:date-style>' +
					'<number:number-style style:name="N5"><style:text-properties fo:color="#FF0000"/><number:text>-</number:text><number:number number:decimal-places="0" number:min-integer-digits="1"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N5P0"/></number:number-style>' +
					'<number:number-style style:name="N5P0"><number:number number:decimal-places="0" number:min-integer-digits="1"/></number:number-style>' +
					'<number:number-style style:name="N6"><number:fraction number:min-integer-digits="1" number:min-numerator-digits="1" number:min-denominator-digits="1" number:max-denominator-value="99"/></number:number-style>',
				automatic: [1, 2, 3, 4, 5, 6]
					.map(
						(n) =>
							`<style:style style:name="s${n}" style:family="table-cell" style:data-style-name="N${n}"/>`,
					)
					.join(''),
				body: table(
					`<table:table-row>${[1, 2, 3, 4, 5, 6].map((n) => `<table:table-cell table:style-name="s${n}" office:value-type="float" office:value="1"/>`).join('')}</table:table-row>`,
				),
			}),
		);
		const formats = [...(book.sheets[0]!.rows.get(0)?.values() ?? [])].map(
			(c) => styleAt(book, c.styleId).numFmt,
		);
		expect(formats).toEqual([
			'#,##0.00',
			'0.00E+00',
			'[h]:mm',
			'dddd, mmmm d, yyyy',
			'0;[Red]-0',
			'# ??/??',
		]);
	});
});

describe('hostile input', () => {
	it('does not expand a repeated empty row or column', async () => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					'<table:table-column table:number-columns-repeated="1048576"/><table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="1048576"/></table:table-row>',
				),
			}),
		);
		expect(book.sheets[0]!.rows.size).toBe(0);
		expect(book.sheets[0]!.rowInfo.size).toBe(0);
	});

	it('stops expanding repeated content at the cell limit and says so', async () => {
		const book = await loadOds(
			await odsPackage({
				body: table(
					'<table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="16384" office:value-type="float" office:value="1"/></table:table-row>',
				),
			}),
		);
		let cells = 0;
		for (const row of book.sheets[0]!.rows.values()) cells += row.size;
		expect(cells).toBeLessThanOrEqual(4_000_000);
		expect(cells).toBeGreaterThan(0);
		expect(book.warnings.join(' ')).toContain('cell limit');
	}, 60_000);

	it('distinguishes a Basic catalog from scripts without opening any modules', async () => {
		const JSZip = (await import('jszip')).default;
		const zip = await JSZip.loadAsync(await odsPackage({ body: table('') }));
		const read = async () => loadOds(await zip.generateAsync({ type: 'uint8array' }));
		zip.file('Dialogs/dialog-lc.xml', 'unused');
		zip.file('Scripts/Example.xml', 'unused');
		const scriptOnly = await read();
		expect(scriptOnly.requiresMacroCopy).toBe(true);
		expect(scriptOnly.hasBasicCatalog).toBeUndefined();
		zip.file('Basic/script-lc.xml', 'not validated by ordinary load');
		const catalog = await read();
		expect(catalog.hasBasicCatalog).toBe(true);
		expect(catalog.requiresMacroCopy).toBe(true);
		expect(catalog.warnings.join(' ')).toContain('omit macros');
	});

	it('refuses a DOCTYPE or entity declaration', async () => {
		const bytes = await odsPackage({ body: table('') });
		const JSZip = (await import('jszip')).default;
		const zip = await JSZip.loadAsync(bytes);
		const xml = await zip.file('content.xml')!.async('string');
		zip.file(
			'content.xml',
			xml.replace(
				'<office:document-content',
				'<!DOCTYPE x [<!ENTITY a "b">]><office:document-content',
			),
		);
		await expect(loadOds(await zip.generateAsync({ type: 'uint8array' }))).rejects.toThrow(
			/DTD|entity/i,
		);
	});

	it('refuses a package that is not a spreadsheet', async () => {
		await expect(
			loadOds(
				await odsPackage({ body: table(''), mimetype: 'application/vnd.oasis.opendocument.text' }),
			),
		).rejects.toThrow('not a spreadsheet');
	});

	it('refuses a package with too many parts or a nesting bomb', async () => {
		await expect(
			loadOds(await odsPackage({ body: table('') }), { maxInputBytes: 100 }),
		).rejects.toThrow();
		const deep = '<table:table-row-group>'.repeat(600);
		await expect(loadOds(await odsPackage({ body: table(deep) }))).rejects.toThrow();
	});
});

describe('flat .fods', () => {
	it('reads a flat document', () => {
		const xml = contentXml({
			body: table(
				'<table:table-row><table:table-cell office:value-type="string"><text:p>flat</text:p></table:table-cell></table:table-row>',
			),
		})
			.replace('office:document-content', 'office:document')
			.replace('</office:document-content>', '</office:document>')
			.replace(
				'office:version',
				'office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version',
			);
		const book = loadFlatOds(new TextEncoder().encode(xml));
		expect(getValue(book.sheets[0]!, 0, 0)).toBe('flat');
	});
});
