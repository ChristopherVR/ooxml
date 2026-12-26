import { describe, expect, it } from 'vitest';
import { normalizeWordClipboardHtml, readTablesOfHtml } from './index';
import {
	CELL_DATA,
	ROW_DATA,
	TABLE_DATA,
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
} from './table-data';

/** The data attributes named `name` in `html`, in order, read as the editor reads them. */
function read(html: string, name: string): unknown[] {
	const readers: Record<string, (value: unknown) => unknown> = {
		[TABLE_DATA]: readClipboardTable,
		[ROW_DATA]: readClipboardRow,
		[CELL_DATA]: readClipboardCell,
	};
	return [...html.matchAll(new RegExp(`${name}="([^"]*)"`, 'g'))].map((match) =>
		readers[name]!(JSON.parse(match[1]!.replaceAll('&quot;', '"'))),
	);
}
const page = (body: string, css = '') => readTablesOfHtml(`<style>${css}</style>${body}`);
const cells = (html: string) => read(html, CELL_DATA);
const table = (html: string) => read(html, TABLE_DATA)[0];
const all = <T>(value: T) => ({ top: value, right: value, bottom: value, left: value });
const line = (sizeEighthPoints: number, color: string, style = 'single') => ({
	style,
	sizeEighthPoints,
	...(color !== 'auto' && { color: `#${color}` }),
});

describe('the tables of a page', () => {
	it('leaves a page without tables, and everything around a table, as it is', () => {
		const text = '<p class="x" onclick="y">A &amp; <b>B</b></p>';
		expect(readTablesOfHtml(text)).toBe(text);
		const html = page(`${text}<table><tr><td>a</td></tr></table>${text}`);
		expect(html.split(text)).toHaveLength(3);
		expect(html).toContain('a</td></tr></table>');
	});

	it("gives a plain table Word's spacing, margins and middle alignment", () => {
		const html = page('<table><tr><td>a</td></tr></table>');
		expect(table(html)).toEqual({ cellMargins: all(15), cellSpacing: 15 });
		expect(cells(html)).toEqual([{ verticalAlign: 'center' }]);
	});

	it('reads the attributes of old pages', () => {
		const html = page(
			'<table border=2 bordercolor=red cellspacing=0 cellpadding=4 width=400 align=center bgcolor="#eeeeff">' +
				'<tr valign=top height=30><td>a</td><td width="30%" bgcolor=yellow valign=bottom>b</td></tr></table>',
		);
		expect(table(html)).toEqual({
			widthTwips: 6000,
			alignment: 'center',
			borders: all(line(12, 'FF0000', 'outset')),
			cellMargins: all(60),
			cellSpacing: 0,
		});
		expect(read(html, ROW_DATA)).toEqual([{ heightTwips: 450, heightRule: 'atLeast' }]);
		const borders = all(line(6, 'FF0000', 'outset'));
		expect(cells(html)).toEqual([
			{ borders, shadingFill: '#EEEEFF' },
			{ borders, shadingFill: '#FFFF00', verticalAlign: 'bottom', widthPercent: 0.3 },
		]);
	});

	it('reads what Chrome copies: a style on every element', () => {
		const html = page(
			'<table style="border-collapse: collapse; width: 500px;"><tbody>' +
				'<tr style="background-color: rgb(242, 242, 242);">' +
				'<th style="border: 1px solid rgb(221, 221, 221); padding: 12px 8px; text-align: left; background-color: rgb(4, 170, 109); color: white;">Company</th>' +
				'<td style="border-top: 3px double blue; vertical-align: baseline;">C</td></tr></tbody></table>',
		);
		expect(table(html)).toEqual({ widthTwips: 7500, cellMargins: all(15) });
		expect(cells(html)).toEqual([
			{
				borders: all(line(6, 'DDDDDD')),
				margins: { top: 180, right: 120, bottom: 180, left: 120 },
				shadingFill: '#04AA6D',
				verticalAlign: 'center',
			},
			{ borders: { top: line(6, '0000FF', 'double') }, shadingFill: '#F2F2F2' },
		]);
		// The text takes its colour and place from the cell; the fill stays with the cell.
		expect(html).toContain(
			'<p style="text-align:left"><span style="color:#FFFFFF"><b>Company</th>',
		);
		expect(html).not.toContain('background');
	});

	it('gives the text of a cell what the cell, its row and the table say of text', () => {
		const text = (body: string, css = '') =>
			page(body, css).replace(/<style>.*?<\/style>| data-docx-\w+="[^"]*"/g, '');
		expect(
			text(
				'<table style="font:italic 700 14px/1.4 Arial;font-weight:400;text-align:start"><tr style="color:navy;background:red"><th>a</th><td class=n>b</td><td align=right><div>c</div></td></tr></table>',
				'.n{font-size:9pt;text-decoration:underline;font-style:normal}',
			),
		).toBe(
			'<table><tr><th><p style="text-align:center"><span style="font-family:Arial;font-size:14px;color:#000080"><b><i>a</th>' +
				'<td class="n"><span style="font-family:Arial;font-size:9pt;color:#000080"><u>b</td>' +
				'<td align="right"><span style="font-family:Arial;font-size:14px;color:#000080"><i><div>c</div></td></tr></table>',
		);
		expect(text('<table><tr><td style="color:red;}x{">a</td></tr></table>')).not.toContain('{');
	});

	it('reads the sheet and column widths that Excel copies', () => {
		const html = page(
			"<table border=0 cellpadding=0 cellspacing=0 width=192 style='border-collapse:collapse;width:144pt'>" +
				"<col width=64 style='width:48pt'><col width=128 style='width:96pt'>" +
				"<tr height=20 style='height:15.0pt'><td class=xl65>a</td><td class=xl66 style='border-left:none'>b</td></tr></table>",
			'<!--table {mso-displayed-decimal-separator:"\\.";} td {padding-top:1px;border:none;vertical-align:bottom;}' +
				' .xl65 {border:.5pt solid windowtext;} .xl66 {border:.5pt solid windowtext;background:yellow;text-align:center;}-->',
		);
		expect(table(html)).toEqual({ widthTwips: 2880, grid: [960, 1920], cellMargins: all(0) });
		const lines = all(line(4, 'auto'));
		expect(cells(html)).toEqual([
			{ borders: lines, margins: { top: 15 }, verticalAlign: 'bottom' },
			{
				borders: { ...lines, left: { style: 'nil' } },
				margins: { top: 15 },
				shadingFill: '#FFFF00',
				verticalAlign: 'bottom',
			},
		]);
		expect(html).toContain('<p style="text-align:center">b');
	});

	it('follows the rules of a style sheet by their weight and what is around', () => {
		const html = page(
			'<table class=report><tr class=h><td class=k>a</td><td>b</td></tr></table><table><tr><td>c</td></tr></table>',
			'.report td.k{background:#111111} .report td{background:#222222;vertical-align:top}' +
				' table>tr.h>td{vertical-align:bottom} td{background:#333333} td:hover{background:#444444}',
		);
		expect(cells(html)).toEqual([
			{ shadingFill: '#111111', verticalAlign: 'bottom' },
			{ shadingFill: '#222222', verticalAlign: 'bottom' },
			{ shadingFill: '#333333', verticalAlign: 'center' },
		]);
	});

	it('reads lengths, places and directions', () => {
		const at = (style: string, attributes = '') =>
			table(
				page(`<table ${attributes} cellpadding=0 style="${style}"><tr><td>a</td></tr></table>`),
			);
		const none = { cellMargins: all(0) };
		expect(at('border-spacing:10px 4px')).toEqual({ ...none, cellSpacing: 75 });
		expect(at('border-collapse:collapse;margin-left:40px')).toEqual({ ...none, indentTwips: 600 });
		expect(at('border-collapse:collapse;margin:0 auto')).toEqual({ ...none, alignment: 'center' });
		expect(at('border-collapse:collapse;width:50%', 'align=right')).toEqual({
			...none,
			widthPercent: 0.5,
			alignment: 'right',
		});
		// The right is where a right-to-left table starts.
		expect(at('border-collapse:collapse', 'dir=rtl align=right')).toEqual({
			...none,
			rightToLeft: true,
		});
		expect(at('border-collapse:collapse;table-layout:fixed;width:10em')).toEqual({
			...none,
			layout: 'fixed',
			widthTwips: 2400,
		});
	});

	it('mixes a see-through fill with white and lets a transparent one hide the row', () => {
		const html = page(
			'<table><tr bgcolor=red><td style="background:rgba(0,0,0,.5)">a</td><td style="background:transparent">b</td><td>c</td></tr></table>',
		);
		expect(cells(html).map((cell) => (cell as { shadingFill?: string }).shadingFill)).toEqual([
			'#808080',
			undefined,
			'#FF0000',
		]);
	});

	it('knows a copied row of this editor without its table', () => {
		const html = readTablesOfHtml(
			`<table data-pm-slice="1 1 -2 []"><tbody><tr ${ROW_DATA}="{}"><td ${CELL_DATA}="{}" style="background:red">a</td></tr></tbody></table>`,
		);
		expect(cells(html)).toEqual([{}]);
	});

	it('leaves a copy of this editor to its own attributes', () => {
		const own = `<table ${TABLE_DATA}="{&quot;cellSpacing&quot;:40}" style="border:9px solid red"><tbody><tr><td ${CELL_DATA}="{}" style="background:red"><p>a</p></td></tr></tbody></table>`;
		const html = readTablesOfHtml(own);
		expect(table(html)).toEqual({ cellSpacing: 40 });
		expect(html).not.toContain('red');
	});
});

describe("the tables of Word's HTML", () => {
	const word = (body: string, options = {}) =>
		normalizeWordClipboardHtml(
			'<html xmlns:w="urn:schemas-microsoft-com:office:word"><head><style>' +
				'table.MsoTableGrid{mso-style-name:"Table Grid";border:solid windowtext 1.0pt;}</style></head>' +
				`<body><!--StartFragment-->${body}<!--EndFragment--></body></html>`,
			options,
		)!;

	it('takes the real lines, margins and spacing over those drawn for browsers', () => {
		const html = word(
			"<table class=MsoNormalTable border=1 cellspacing=12 cellpadding=0 style='mso-cellspacing:6.0pt;" +
				'mso-table-layout-alt:fixed;border:solid windowtext 1.0pt;border-top:double red 4.5pt;' +
				'mso-border-alt:solid windowtext .5pt;mso-border-top-alt:double red 4.5pt;' +
				"mso-padding-alt:3.0pt 5.0pt 2.0pt 10.0pt;mso-border-insideh:.5pt solid windowtext'>" +
				"<tr style='page-break-inside:avoid;height:35.0pt;mso-height-rule:exactly'>" +
				"<td width=200 valign=bottom style='width:150.0pt;border-top:none;border-left:none;" +
				'border-bottom:dashed #336699 1.0pt;border-right:dashed #336699 1.0pt;' +
				'mso-border-top-alt:dot-dash #336699 .75pt;mso-border-left-alt:double #CC0000 2.25pt;' +
				'mso-border-alt:dot-dash #336699 .75pt;mso-border-left-alt:double #CC0000 2.25pt;' +
				"mso-rotate:90;writing-mode:sideways-lr'><p class=MsoNormal>a</p></td></tr></table>",
		);
		expect(table(html)).toEqual({
			layout: 'fixed',
			cellSpacing: 60,
			cellMargins: { top: 60, right: 100, bottom: 40, left: 200 },
			borders: {
				...all(line(4, 'auto')),
				top: line(12, 'FF0000', 'double'),
				insideH: line(4, 'auto'),
			},
		});
		expect(read(html, ROW_DATA)).toEqual([
			{ heightTwips: 700, heightRule: 'exact', cantSplit: true },
		]);
		expect(cells(html)).toEqual([
			{
				widthTwips: 3000,
				verticalAlign: 'bottom',
				textDirection: 'btLr',
				borders: { ...all(line(6, '336699', 'dotDash')), left: line(6, 'CC0000', 'double') },
			},
		]);
	});

	it('puts together a line whose style, width and colour stand apart', () => {
		const html = word(
			"<table><tr><td style='border-top:#00AA55;border-left:#336699;border-style:double;border-width:3.0pt;" +
				'mso-border-top-alt:#00AA55;mso-border-left-alt:#336699;mso-border-style-alt:' +
				"thin-thick-small-gap;mso-border-width-alt:3.0pt'><p>a</p></td></tr></table>",
		);
		const borders = (cells(html)[0] as { borders: Record<string, unknown> }).borders;
		expect(borders.top).toEqual(line(12, '00AA55', 'thinThickSmallGap'));
		expect(borders.left).toEqual(line(12, '336699', 'thinThickSmallGap'));
	});

	it('swaps the lines of a right-to-left table back, and its place, but not its margins', () => {
		const html = word(
			"<div align=left><table dir=rtl style='border-collapse:collapse'><tr>" +
				"<td style='mso-border-right-alt:solid red 1.0pt;border-right:solid red 1.0pt;padding:0in 0in 0in 15.0pt'><p>a</p></td></tr></table></div>",
		);
		expect(table(html)).toMatchObject({ rightToLeft: true, alignment: 'right' });
		expect(cells(html)).toEqual([
			{
				verticalAlign: 'center',
				borders: { left: line(8, 'FF0000') },
				margins: { top: 0, right: 0, bottom: 0, left: 300 },
			},
		]);
	});

	it('turns the cells that stand for left out columns back into those', () => {
		const gap = "<td style='mso-cell-special:placeholder;border:none' colspan=2><p>&nbsp;</td>";
		const html = word(
			`<table><tr style='mso-row-margin-left:100.0pt'>${gap}<td><p>a</p></td></tr>` +
				`<tr style='mso-row-margin-right:50.0pt'><td><p>b</p></td>${gap}</tr></table>`,
		);
		expect(read(html, ROW_DATA)).toEqual([
			{ gridBefore: 2, widthBeforeTwips: 2000 },
			{ gridAfter: 2, widthAfterTwips: 1000 },
		]);
		expect(html.match(/<td/g)).toHaveLength(2);
	});

	it("uses the document's table style of the same name, without lines of the table's own", () => {
		const html = word('<table class=MsoTableGrid><tr><td><p>a</p></td></tr></table>', {
			tableStyleId: (name: string) => (name === 'Table Grid' ? 'Grid1' : undefined),
		});
		expect(table(html)).toMatchObject({ style: 'Grid1' });
		expect(table(html)).not.toHaveProperty('borders');
		expect(
			table(word('<table class=MsoTableGrid><tr><td><p>a</p></td></tr></table>')),
		).toMatchObject({ borders: all(line(8, 'auto')) });
	});
});

describe('table data from a hostile page', () => {
	it('lets nothing through but known properties of the right kind and size', () => {
		expect(
			readClipboardTable({
				style: 'x'.repeat(300),
				widthTwips: 1e9,
				widthPercent: Infinity,
				indentTwips: -1e9,
				alignment: 'justify',
				grid: Array.from({ length: 64 }, () => 1),
				look: { firstRow: 'yes', noVBand: true },
				borders: {
					top: { style: 'url(x)', sizeEighthPoints: 1e6, color: 'red;}', art: 'x' },
					middle: { style: 'single' },
				},
				floating: { xTwips: 1 },
				sourceXml: '<w:tbl/>',
			}),
		).toEqual({
			widthTwips: 31_680,
			look: { noVBand: true },
			borders: { top: { sizeEighthPoints: 96 } },
		});
		expect(
			readClipboardCell({
				shadingFill: 'url(https://a.test)',
				textDirection: 'up',
				margins: { left: -5, top: 1e9, constructor: 1 },
				styled: { styled: { shadingFill: 'FF0000' }, shadingFill: '00FF00' },
			}),
		).toEqual({ margins: { top: 31_680 }, styled: { shadingFill: '#00FF00' } });
		expect(
			readClipboardRow({ gridBefore: 1e9, heightRule: 'x', header: 1, contentControl: {} }),
		).toEqual({ gridBefore: 63 });
		for (const value of [null, 3, 'x', [], undefined])
			expect(readClipboardTable(value)).toEqual({});
	});

	it('does not repeat long names and values of a style sheet in every cell', () => {
		const long = 'x'.repeat(20_000);
		const html =
			`<style>td{font-family:${long};color:red}</style><table class=${long}>` +
			`${'<td>'.repeat(1000)}</table>`;
		const read = readTablesOfHtml(html);
		expect(read.length).toBeLessThan(html.length + 200_000);
		expect(read).toContain('color:#FF0000');
	});
});
