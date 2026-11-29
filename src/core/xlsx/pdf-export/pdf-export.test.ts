import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf, listXlsxPdfSheets } from './index';

it('uses print area, titles, manual breaks and first-page numbering in the PDF', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const sheet = workbook.sheets[0]!;
	edit.setCellInput(0, 0, 0, 'Title row');
	edit.setCellInput(0, 1, 0, 'First data');
	edit.setCellInput(0, 2, 0, 'Second data');
	edit.setCellInput(0, 1, 2, 'Outside print area');
	edit.setPageSetup(0, {
		orientation: 'landscape',
		printArea: parseRange('A1:B3')!,
		firstPageNumber: 5,
		differentFirst: true,
		firstHeader: '&LFirst &P of &N',
		header: '&LRegular &P of &N',
	});
	edit.setPrintTitles(0, { rows: { start: 0, end: 0 } });
	edit.setPageBreak(0, 'row', 2);
	sheet.printOptions = { headings: true, gridLines: true };
	const { bytes, report } = await exportXlsxPdf(workbook);
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(2);
	expect(report.sheets).toEqual([{ index: 0, name: sheet.name, pages: 2 }]);
	const first = await pdf.page(0);
	const next = await pdf.page(1);
	expect(first).toMatchObject({ width: 792, height: 612 });
	expect(first.spans.map((span) => span.text)).toEqual(
		expect.arrayContaining(['First 5 of 2', 'Title row', 'First data']),
	);
	expect(next.spans.map((span) => span.text)).toEqual(
		expect.arrayContaining(['Regular 6 of 2', 'Title row', 'Second data']),
	);
	expect(first.spans.some((span) => span.text.includes('Outside'))).toBe(false);
});

it('selects worksheets, and skips empty sheets and hidden worksheets by default', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const hidden = edit.addSheet('Hidden');
	edit.addSheet('Empty');
	edit.setCellInput(0, 0, 0, 'Visible value');
	edit.setCellInput(hidden, 0, 0, 'Hidden value');
	workbook.sheets[hidden]!.state = 'hidden';
	expect(listXlsxPdfSheets(workbook).map(({ visible }) => visible)).toEqual([true, false, true]);
	const result = await exportXlsxPdf(workbook);
	expect(result.report.pages).toBe(1);
	expect(result.report.sheets.map((sheet) => sheet.pages)).toEqual([1, 0]);
	const all = await exportXlsxPdf(workbook, { sheets: 'all' });
	expect(all.report.pages).toBe(2);
	const chosen = await openPdf((await exportXlsxPdf(workbook, { sheets: [hidden] })).bytes);
	expect((await chosen.page(0)).spans[0]?.text).toBe('Hidden value');
});

it('uses a drawing as a printable range and keeps a column chart selectable', async () => {
	const workbook = createWorkbook();
	workbook.sheets[0]!.drawings.push({
		kind: 'chart',
		anchor: {
			from: { row: 3, col: 2, colOffset: 0, rowOffset: 0 },
			ext: { cx: 3810000, cy: 2857500 },
		},
		chartType: 'column',
		title: 'Quarterly sales',
		showLegend: false,
		series: [{ name: 'North', categories: ['Q1', 'Q2'], values: [10, 20] }],
	});
	const { bytes, report } = await exportXlsxPdf(workbook);
	const page = await (await openPdf(bytes)).page(0);
	expect(report.pages).toBe(1);
	expect(report.omitted).toEqual([]);
	expect(page.spans.map((span) => span.text).join(' ')).toContain('Quarterly sales');
	expect(page.images).toEqual([]);
});
