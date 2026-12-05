import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { BUILTIN_NUMBER_FORMATS } from '../numfmt/builtins';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf, type XlsxPdfOptions } from './index';

// 2026-12-03.
const DATE = 46359;

function workbook(paperSize?: number) {
	const book = createWorkbook();
	const edit = createEditSession(book);
	const rows: [number, string][] = [
		[1800, BUILTIN_NUMBER_FORMATS[4]!],
		[DATE, BUILTIN_NUMBER_FORMATS[14]!],
		[DATE, 'dd/mm/yyyy'],
		[DATE, 'yyyy-mm-dd'],
		[DATE, 'dddd, mmmm d'],
	];
	rows.forEach(([value, numFmt], row) => {
		edit.setCellValue(0, row, 0, value);
		edit.applyStyle(0, [parseRange(`A${row + 1}`)!], { numFmt });
	});
	// A column wide enough for `12/3/2026` but not for the ten characters of `03.12.2026`.
	edit.setCellValue(0, 0, 2, DATE);
	edit.applyStyle(0, [parseRange('C1')!], { numFmt: BUILTIN_NUMBER_FORMATS[14]! });
	edit.setColumnWidth(0, [2], 10);
	edit.setColumnWidth(0, [0], 30);
	if (paperSize !== undefined) edit.setPageSetup(0, { paperSize });
	return book;
}

async function exported(options: XlsxPdfOptions, paperSize?: number) {
	const { bytes } = await exportXlsxPdf(workbook(paperSize), { now: new Date(0), ...options });
	const page = await (await openPdf(bytes)).page(0);
	return { width: page.width, height: page.height, texts: page.spans.map(({ text }) => text) };
}

describe('exportXlsxPdf machine options', () => {
	it('keeps Letter and en-US formats without options', async () => {
		const page = await exported({});
		expect(page).toMatchObject({ width: 612, height: 792 });
		expect(page.texts).toEqual(
			expect.arrayContaining(['1,800.00', '12/3/2026', '03/12/2026', '2026-12-03']),
		);
		expect(page.texts).toContain('Thursday, December 3');
		expect(page.texts.some((text) => /^#+$/.test(text))).toBe(false);
	});

	it('uses the default paper size only for sheets that save none', async () => {
		const a4 = await exported({ defaultPaperSize: 9 });
		expect(a4.width).toBeCloseTo(595.28, 1);
		expect(a4.height).toBeCloseTo(841.89, 1);
		expect(await exported({ defaultPaperSize: 9 }, 1)).toMatchObject({ width: 612, height: 792 });
	});

	it('formats locale-aware number formats with the locale', async () => {
		const { texts } = await exported({ locale: 'de-DE' });
		expect(texts).toEqual(expect.arrayContaining(['1.800,00', '03.12.2026', '2026-12-03']));
		expect(texts).toContain('03/12/2026');
		expect(texts).toContain('Donnerstag, Dezember 3');
		expect(texts).not.toContain('12/3/2026');
		// The narrow column overflows with the localised text, as Excel does.
		expect(texts.some((text) => /^#+$/.test(text))).toBe(true);
	});

	it('shows a declared format as written even when its code is a built-in one', async () => {
		// Row 1 holds 2001-02-01 08:05 under built-in ids 15, 14 and 22, each followed by the same
		// code declared as a numFmt of the workbook (164 to 166) or redefining id 16.
		const ids = [15, 164, 14, 165, 22, 166, 16];
		const declared = { 164: 'd-mmm-yy', 165: 'm/d/yyyy', 166: 'm/d/yyyy h:mm', 16: 'd-mmm' };
		const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
		const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const numFmts = Object.entries(declared)
			.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${code}"/>`)
			.join('');
		const xfs = ids.map((id) => `<xf numFmtId="${id}" applyNumberFormat="1"/>`).join('');
		const cells = ids.map((_, i) => `<c r="${'ABCDEFG'[i]}1" s="${i + 1}"><v>36923.33681</v></c>`);
		const bytes = zipSync({
			'[Content_Types].xml': strToU8(
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
			),
			'_rels/.rels': strToU8(
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
			),
			'xl/workbook.xml': strToU8(
				`<workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
			),
			'xl/_rels/workbook.xml.rels': strToU8(
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
			),
			'xl/styles.xml': strToU8(
				`<styleSheet ${ns}><numFmts count="4">${numFmts}</numFmts><cellXfs count="8"><xf numFmtId="0"/>${xfs}</cellXfs></styleSheet>`,
			),
			'xl/worksheets/sheet1.xml': strToU8(
				`<worksheet ${ns}><cols><col min="1" max="7" width="24" customWidth="1"/></cols><sheetData><row r="1">${cells.join('')}</row></sheetData></worksheet>`,
			),
		});
		const shown = async (locale: string) => {
			const { bytes: pdf } = await exportXlsxPdf(await loadXlsx(bytes), {
				now: new Date(0),
				locale,
			});
			const reader = await openPdf(pdf);
			const texts: string[] = [];
			for (let index = 0; index < reader.pageCount; index++)
				texts.push(...(await reader.page(index)).spans.map(({ text }) => text));
			return texts;
		};
		// Excel pads the built-in forms and shows each declared code as written, the redefined id 16
		// included, under any regional settings.
		expect(await shown('en-GB')).toEqual([
			'01-Feb-01',
			'1-Feb-01',
			'01/02/2001',
			'2/1/2001',
			'01/02/2001 08:05',
			'2/1/2001 8:05',
			'1-Feb',
		]);
		expect((await shown('pl-PL')).slice(0, 2)).toEqual(['1.lut.01', '1-lut-01']);
	});
});
