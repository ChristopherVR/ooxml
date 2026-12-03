import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { BUILTIN_NUMBER_FORMATS } from '../numfmt/builtins';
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
});
