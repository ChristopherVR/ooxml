import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getValue, putCell } from '../cells';
import { cellError, type Workbook } from '../model';
import { internStyle, styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { loadXlsx } from '../read';
import { saveXlsx } from '../write';
import { loadOds } from './read';
import { saveOds } from './write';
import { odsPackage, table } from './test-support';

const roundTrip = async (book: Workbook): Promise<Workbook> => loadOds(await saveOds(book));

describe('package', () => {
	it('reports VBA loss to callers exporting a macro-enabled workbook', async () => {
		const book = await loadXlsx(
			await saveXlsx(createWorkbook(), { vbaProject: Uint8Array.of(1, 2, 3) }),
		);
		let lost: string[] = [];
		await saveOds(book, { onLoss: (messages) => (lost = messages) });
		expect(lost).toContain('VBA projects and macro sheets are not preserved in .ods.');
	});

	it('stores the mimetype first and uncompressed, with a manifest', async () => {
		const bytes = await saveOds(createWorkbook());
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		expect(view.getUint32(0, true)).toBe(0x04034b50);
		expect(view.getUint16(8, true)).toBe(0);
		expect(new TextDecoder().decode(bytes.subarray(30, 38))).toBe('mimetype');
		expect(view.getUint16(28, true)).toBe(0);
		const zip = await JSZip.loadAsync(bytes);
		expect(await zip.file('mimetype')!.async('string')).toBe(
			'application/vnd.oasis.opendocument.spreadsheet',
		);
		expect(Object.keys(zip.files)).toEqual(
			expect.arrayContaining([
				'META-INF/manifest.xml',
				'content.xml',
				'styles.xml',
				'meta.xml',
				'settings.xml',
			]),
		);
		expect(await zip.file('META-INF/manifest.xml')!.async('string')).toContain(
			'manifest:full-path="content.xml"',
		);
	});

	it('is byte-identical for the same workbook', async () => {
		const a = await saveOds(createWorkbook());
		const b = await saveOds(createWorkbook());
		expect(Buffer.from(a).equals(Buffer.from(b))).toBe(true);
	});
});

describe('characters XML cannot carry', () => {
	it('drops them and keeps markup characters, so the content part stays well-formed', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		putCell(sheet, 0, 0, { value: 'a\u0001<b>&"c"\uFFFF' });
		sheet.name = 'S\u0002"1"';
		const bytes = await saveOds(book);
		const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
		expect(/[\u0001\u0002\uFFFF]/.test(xml)).toBe(false);
		const back = await loadOds(bytes);
		expect(back.sheets[0]!.name).toBe('S"1"');
		expect(getValue(back.sheets[0]!, 0, 0)).toBe('a<b>&"c"');
	});
});

describe('round trip', () => {
	it('keeps values, formulas, errors and text with line breaks and runs of spaces', async () => {
		const book = createWorkbook({ sheets: ['Data', 'My Sheet'] });
		const [data, other] = book.sheets;
		putCell(data!, 0, 0, { value: 'a  b\nc\td & <e>' });
		putCell(data!, 0, 1, { value: 2.5 });
		putCell(data!, 0, 2, { value: true });
		putCell(data!, 0, 3, { value: 7, formula: "SUM(A2:B3)+'My Sheet'!A1" });
		putCell(data!, 0, 4, { value: cellError('#N/A'), formula: 'NA()' });
		putCell(data!, 1, 0, { value: 1, formula: 'XLOOKUP(1,A:A,B:B)+Rate' });
		putCell(other!, 0, 0, { value: 'x', formula: 'IF(Data!A1="x","a;b","c")' });
		book.definedNames.push(
			{ name: 'Rate', formula: '0.5' },
			{ name: 'Box', formula: 'Data!$A$1:$B$2' },
		);
		const back = await roundTrip(book);
		const d = back.sheets[0]!;
		expect(getValue(d, 0, 0)).toBe('a  b\nc\td & <e>');
		expect(getValue(d, 0, 1)).toBe(2.5);
		expect(getValue(d, 0, 2)).toBe(true);
		expect(d.rows.get(0)?.get(3)).toMatchObject({ value: 7, formula: "SUM(A2:B3)+'My Sheet'!A1" });
		expect(d.rows.get(0)?.get(4)).toMatchObject({ value: { error: '#N/A' }, formula: 'NA()' });
		expect(d.rows.get(1)?.get(0)?.formula).toBe('XLOOKUP(1,A:A,B:B)+Rate');
		expect(back.sheets[1]!.name).toBe('My Sheet');
		expect(back.sheets[1]!.rows.get(0)?.get(0)?.formula).toBe('IF(Data!A1="x","a;b","c")');
		expect(back.definedNames).toEqual(
			[
				{ name: 'Box', formula: 'Data!$A$1:$B$2' },
				{ name: 'Rate', formula: '0.5' },
			].sort(
				(a, b) =>
					book.definedNames.findIndex((n) => n.name === a.name) -
					book.definedNames.findIndex((n) => n.name === b.name),
			),
		);
	});

	it('keeps array formulas, merges, notes and links', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		putCell(sheet, 0, 0, {
			value: 2,
			formula: 'A4:A5*2',
			arrayRange: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
		});
		putCell(sheet, 1, 0, { value: 4 });
		putCell(sheet, 3, 0, { value: 'merged' });
		sheet.merges.push({ start: { row: 3, col: 0 }, end: { row: 5, col: 2 } });
		sheet.comments.push({ address: { row: 3, col: 0 }, author: 'Ann', text: 'one\ntwo' });
		putCell(sheet, 7, 0, { value: 'site' });
		sheet.hyperlinks.push({
			range: { start: { row: 7, col: 0 }, end: { row: 7, col: 0 } },
			target: 'https://example.com/?a=1&b=2',
		});
		sheet.hyperlinks.push({
			range: { start: { row: 7, col: 0 }, end: { row: 7, col: 0 } },
			target: 'javascript:alert(1)',
		});
		const back = (await roundTrip(book)).sheets[0]!;
		expect(back.rows.get(0)?.get(0)?.arrayRange).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 1, col: 0 },
		});
		expect(back.merges).toEqual(sheet.merges);
		expect(back.comments).toEqual(sheet.comments);
		expect(back.hyperlinks).toEqual([
			{
				range: { start: { row: 7, col: 0 }, end: { row: 7, col: 0 } },
				target: 'https://example.com/?a=1&b=2',
			},
		]);
	});

	it('keeps sizes, hidden rows and columns, tab colour, hidden sheets and panes', async () => {
		const book = createWorkbook({ sheets: ['A', 'B'] });
		const [a, b] = book.sheets;
		putCell(a!, 5, 5, { value: 1 });
		a!.columns.push(
			{ min: 1, max: 2, width: 20.7109375, customWidth: true },
			{ min: 4, max: 4, hidden: true },
		);
		a!.rowInfo.set(2, { height: 33, customHeight: true });
		a!.rowInfo.set(3, { hidden: true });
		a!.tabColor = { rgb: 'FF00AA00' };
		a!.view.freeze = { rows: 2, cols: 1 };
		a!.view.zoom = 120;
		b!.state = 'hidden';
		book.activeSheet = 1;
		const back = await roundTrip(book);
		const r = back.sheets[0]!;
		expect(r.columns.find((c) => c.min === 1)).toMatchObject({ min: 1, max: 2 });
		expect(r.columns.find((c) => c.min === 1)?.width).toBeCloseTo(20.7109375, 1);
		expect(r.columns.find((c) => c.min === 4)?.hidden).toBe(true);
		expect(r.rowInfo.get(2)).toMatchObject({ height: 33, customHeight: true });
		expect(r.rowInfo.get(3)?.hidden).toBe(true);
		expect(r.tabColor).toEqual({ rgb: 'FF00AA00' });
		expect(r.view.freeze).toEqual({ rows: 2, cols: 1 });
		expect(r.view.zoom).toBe(120);
		expect(back.sheets[1]!.state).toBe('hidden');
		expect(back.activeSheet).toBe(1);
	});

	it('keeps cell formats', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		const base = styleAt(book, 0);
		const id = internStyle(book, {
			...base,
			font: {
				...base.font,
				name: 'Arial',
				size: 14,
				bold: true,
				italic: true,
				underline: 'double',
				strike: true,
				color: { rgb: 'FF0000FF' },
				vertAlign: 'superscript',
			},
			fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFFFF00' } },
			border: {
				left: { style: 'thin', color: { rgb: 'FF000000' } },
				bottom: { style: 'double', color: { rgb: 'FFFF0000' } },
			},
			alignment: {
				horizontal: 'right',
				vertical: 'center',
				wrapText: true,
				indent: 2,
				textRotation: 45,
			},
			numFmt: '0.0%',
		});
		putCell(sheet, 0, 0, { value: 0.25, styleId: id });
		const back = await roundTrip(book);
		const style = styleAt(back, back.sheets[0]!.rows.get(0)?.get(0)?.styleId);
		expect(style.font).toMatchObject({
			name: 'Arial',
			size: 14,
			bold: true,
			italic: true,
			underline: 'double',
			strike: true,
			color: { rgb: 'FF0000FF' },
			vertAlign: 'superscript',
		});
		expect(style.fill).toMatchObject({ pattern: 'solid', fgColor: { rgb: 'FFFFFF00' } });
		expect(style.border.left?.style).toBe('thin');
		expect(style.border.bottom).toMatchObject({ style: 'double', color: { rgb: 'FFFF0000' } });
		expect(style.alignment).toMatchObject({
			horizontal: 'right',
			vertical: 'center',
			wrapText: true,
			indent: 2,
			textRotation: 45,
		});
		expect(style.numFmt).toBe('0.0%');
	});

	it('keeps dates and times', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		const date = internStyle(book, { ...styleAt(book, 0), numFmt: 'yyyy-mm-dd hh:mm' });
		const time = internStyle(book, { ...styleAt(book, 0), numFmt: 'h:mm:ss' });
		putCell(sheet, 0, 0, { value: 45000.75, styleId: date });
		putCell(sheet, 0, 1, { value: 0.5208333333333334, styleId: time });
		const back = await roundTrip(book);
		expect(getValue(back.sheets[0]!, 0, 0)).toBeCloseTo(45000.75, 6);
		expect(getValue(back.sheets[0]!, 0, 1)).toBeCloseTo(0.5208333333333334, 4);
	});

	it.each([
		'#,##0.00;[Red]-#,##0.00',
		'0.00E+00',
		'# ?/?',
		'# ??/??',
		'dddd, mmmm d, yyyy h:mm AM/PM',
		'[h]:mm:ss',
		'000',
		'@',
		'0;-0;"zero"',
		'0%',
		'h:mm',
		'mmm-yy',
		'0.0',
		'#,##0',
		'$#,##0.00',
		'hh:mm:ss.00',
		'0.00,',
	])('keeps the number format %s', async (code) => {
		const book = createWorkbook();
		putCell(book.sheets[0]!, 0, 0, {
			value: 1234.5,
			styleId: internStyle(book, { ...styleAt(book, 0), numFmt: code }),
		});
		const back = await roundTrip(book);
		expect(styleAt(back, back.sheets[0]!.rows.get(0)?.get(0)?.styleId).numFmt).toBe(code);
	});

	it('keeps document properties', async () => {
		const book = createWorkbook();
		book.properties = {
			title: 'T & U',
			creator: 'Ann',
			keywords: 'a, b',
			created: '2020-01-02T03:04:05Z',
		};
		const back = await roundTrip(book);
		expect(back.properties).toMatchObject({
			title: 'T & U',
			creator: 'Ann',
			keywords: 'a, b',
			created: '2020-01-02T03:04:05Z',
		});
	});
});

describe('what an .ods cannot hold', () => {
	it('saves a formula it cannot write as its value and reports it', async () => {
		const book = createWorkbook();
		putCell(book.sheets[0]!, 0, 0, { value: 3, formula: 'Table1[[#This Row],[x]]' });
		let lost: string[] = [];
		const back = await loadOds(await saveOds(book, { onLoss: (m) => (lost = m) }));
		expect(back.sheets[0]!.rows.get(0)?.get(0)).toMatchObject({ value: 3 });
		expect(back.sheets[0]!.rows.get(0)?.get(0)?.formula).toBeUndefined();
		expect(lost).toEqual(['Some formulas were saved as values.']);
	});

	it('reports conditional formatting and validation', async () => {
		const book = createWorkbook();
		book.sheets[0]!.dataValidations.push({ ranges: [], type: 'list' });
		let lost: string[] = [];
		await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual(['Data validation is not saved in .ods.']);
	});

	it('writes a very large merge unmerged', async () => {
		const book = createWorkbook();
		book.sheets[0]!.merges.push({ start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 0 } });
		let lost: string[] = [];
		const back = await loadOds(await saveOds(book, { onLoss: (m) => (lost = m) }));
		expect(back.sheets[0]!.merges).toEqual([]);
		expect(lost).toContain('Very large merged cells were saved unmerged.');
	});
});

describe('Excel-authored ODS pictures', () => {
	it.each(['media/image1.png', './media/image1.png', 'Pictures/image1.png'])(
		'round-trips the original picture and accessible description at %s',
		async (href) => {
			const png = Uint8Array.from(
				Buffer.from(
					'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAAA2iEnWAAAAEElEQVR4nGP4z8AARAwoFABE0AX7pM/egAAAAABJRU5ErkJggg==',
					'base64',
				),
			);
			const frame = `<table:shapes><draw:frame draw:name="Figure" svg:x="2pt" svg:y="1pt" svg:width="30pt" svg:height="30pt"><draw:image xlink:href="${href}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/><svg:desc>Amounts &amp; totals</svg:desc></draw:frame></table:shapes>`;
			const zip = await JSZip.loadAsync(await odsPackage({ body: table(frame) }));
			zip.file(href.replace(/^\.\//, ''), png);
			const original = await loadOds(await zip.generateAsync({ type: 'uint8array' }));
			const checkPicture = (book: Workbook) => {
				const image = book.sheets[0]?.drawings[0];
				expect(image).toMatchObject({
					kind: 'image',
					name: 'Figure',
					description: 'Amounts & totals',
					contentType: 'image/png',
				});
				if (image?.kind !== 'image') throw new Error('Expected picture');
				expect(book.source?.parts.get(image.partName)).toEqual(png);
			};
			checkPicture(original);
			checkPicture(await roundTrip(original));
			checkPicture(await loadXlsx(await saveXlsx(original)));
		},
	);
});

describe('ODS print notes', () => {
	it('keeps annotations-enabled printing through ODS and XLSX', async () => {
		const book = createWorkbook();
		book.sheets[0]!.pageSetup = { cellComments: 'asDisplayed' };
		const ods = await saveOds(book);
		const zip = await JSZip.loadAsync(ods);
		expect(await zip.file('styles.xml')!.async('string')).toMatch(
			/style:print="[^"]*\bannotations\b/,
		);
		const fromOds = await loadOds(ods);
		expect(fromOds.sheets[0]!.pageSetup?.cellComments).toBe('asDisplayed');
		const fromXlsx = await loadXlsx(await saveXlsx(fromOds));
		expect(fromXlsx.sheets[0]!.pageSetup?.cellComments).toBe('asDisplayed');
	});

	it('warns rather than silently changing end-of-sheet notes to in-place printing', async () => {
		const book = createWorkbook();
		book.sheets[0]!.pageSetup = { cellComments: 'atEnd' };
		const fromXlsx = await loadXlsx(await saveXlsx(book));
		expect(fromXlsx.sheets[0]!.pageSetup?.cellComments).toBe('atEnd');
		let lost: string[] = [];
		const ods = await saveOds(fromXlsx, { onLoss: (messages) => (lost = messages) });
		expect(lost).toContain('Printing notes at the end of a sheet is not preserved in .ods.');
		expect((await loadOds(ods)).sheets[0]!.pageSetup?.cellComments).toBeUndefined();
	});
});

describe('different first-page print headers and footers', () => {
	it('keeps first-page regions and fields separate from ordinary and even pages', async () => {
		const book = createWorkbook();
		book.sheets[0]!.pageSetup = {
			header: '&CEvery &P',
			footer: '&CEnd report',
			differentOddEven: true,
			evenHeader: '&LEven',
			differentFirst: true,
			firstHeader: '&COpening &P of &N',
			firstFooter: '&RFirst-only footer',
		};
		const loss: string[] = [];
		const saved = await saveOds(book, { onLoss: (messages) => loss.push(...messages) });
		const reopened = (await loadOds(saved)).sheets[0]?.pageSetup;
		expect(reopened).toMatchObject(book.sheets[0]!.pageSetup!);
		expect(loss).toEqual([]);
	});
	it('does not treat empty first-page placeholders as activating a different first page', async () => {
		const book = createWorkbook();
		book.sheets[0]!.pageSetup = { header: '&CEvery &P' };
		const zip = await JSZip.loadAsync(await saveOds(book));
		const styles = await zip.file('styles.xml')!.async('string');
		zip.file(
			'styles.xml',
			styles.replace(
				'</style:master-page>',
				'<style:header-first/><style:footer-first><style:region-center><text:p/></style:region-center></style:footer-first></style:master-page>',
			),
		);
		const reopened = (await loadOds(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
			?.pageSetup;
		expect(reopened?.differentFirst).toBeUndefined();
		expect(reopened?.firstHeader).toBeUndefined();
		expect(reopened?.firstFooter).toBeUndefined();
	});
	it('reports when empty different first pages cannot survive in ODS', async () => {
		const book = createWorkbook();
		book.sheets[0]!.pageSetup = { header: '&CEvery &P', differentFirst: true };
		const loss: string[] = [];
		await saveOds(book, { onLoss: (messages) => loss.push(...messages) });
		expect(loss).toContain('Blank first-page headers and footers are not kept separate in .ods.');
	});
});

describe('printed header and footer margins', () => {
	it.each([
		{ top: 1, bottom: 1.25, header: 0.25, footer: 0.375 },
		{ top: 1, bottom: 1.25, header: 0, footer: 0 },
	])('round-trips body and edge distances independently ($header/$footer)', async (edges) => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		const margins = { left: 0.7, right: 0.7, ...edges };
		sheet.pageSetup = { margins, header: '&CStatus summary', footer: '&CEnd of report' };
		const bytes = await saveOds(book);
		const zip = await JSZip.loadAsync(bytes);
		const styles = await zip.file('styles.xml')!.async('string');
		expect(styles).toContain(
			`fo:margin-top="${edges.header}in" fo:margin-bottom="${edges.footer}in"`,
		);
		expect(styles).toContain(`fo:min-height="${edges.top - edges.header}in"`);
		expect(styles).toContain(`fo:min-height="${edges.bottom - edges.footer}in"`);
		const saved = (await loadOds(bytes)).sheets[0];
		expect(saved?.pageSetup?.margins).toEqual(margins);
		expect(saved?.pageSetup?.header).toContain('Status summary');
		expect(saved?.pageSetup?.footer).toContain('End of report');
	});
});

it('includes the ODS header-to-body gap in the top print margin', async () => {
	const book = createWorkbook();
	book.sheets[0]!.pageSetup = {
		margins: { top: 1, bottom: 1.25, header: 0.25, footer: 0.375, left: 0.7, right: 0.7 },
	};
	const zip = await JSZip.loadAsync(await saveOds(book));
	const styles = await zip.file('styles.xml')!.async('string');
	zip.file(
		'styles.xml',
		styles.replace(
			'fo:min-height="0.75in" fo:margin-bottom="0in"',
			'fo:min-height="0.5in" fo:margin-bottom="0.25in"',
		),
	);
	const imported = await loadOds(await zip.generateAsync({ type: 'uint8array' }));
	expect(imported.sheets[0]?.pageSetup?.margins).toMatchObject({ top: 1, header: 0.25 });
});

it('warns about an ODS header or footer margin beyond the body', async () => {
	const book = createWorkbook();
	book.sheets[0]!.pageSetup = {
		margins: { top: 1, bottom: 1.25, header: 1.5, footer: 1.75, left: 0.7, right: 0.7 },
	};
	const loss: string[] = [];
	const saved = await saveOds(book, { onLoss: (messages) => loss.push(...messages) });
	expect(loss).toContain('Header or footer margins beyond the print body were reduced in .ods.');
	expect((await loadOds(saved)).sheets[0]?.pageSetup?.margins).toMatchObject({
		top: 1,
		bottom: 1.25,
		header: 1,
		footer: 1.25,
	});
});
