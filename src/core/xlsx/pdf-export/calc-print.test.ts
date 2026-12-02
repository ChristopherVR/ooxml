import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { createEditSession } from '../edit/session';
import { PRINT_MARGINS } from '../layout/print-layout';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

it('uses Calc column dimensions when deciding where to break the page', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'First column');
	edit.setCellValue(0, 0, 9, 'Tenth column');
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.pages).toBe(1);
	const pdf = await openPdf(bytes);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual([
		'First column',
		'Tenth column',
	]);
});

it('prints one header-only page when the selected sheets contain no printable data', async () => {
	const workbook = createWorkbook({ sheets: ['Hidden', 'Visible', 'Other'] });
	workbook.sheets[0]!.state = 'hidden';
	createEditSession(workbook).setPageSetup(1, { header: '&C&A', footer: '&CPage &P of &N' });
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.sheets).toEqual([
		{ index: 1, name: 'Visible', pages: 1 },
		{ index: 2, name: 'Other', pages: 0 },
	]);
	const pdf = await openPdf(bytes);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual(['Visible', 'Page 1 of 1']);
});

it('skips leading blank pages when only a drawing occupies the print area', async () => {
	const workbook = createWorkbook();
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'shape',
		anchor: {
			from: { row: 2, col: 12, rowOffset: 0, colOffset: 0 },
			ext: { cx: 500000, cy: 400000 },
		},
		shape: {
			kind: 'shape',
			frame: { x: 0, y: 0, width: 500000, height: 400000 },
			geometry: 'rect',
			fill: { kind: 'solid', color: { kind: 'srgb', value: 'FF0000', transforms: [] } },
		},
	});
	expect((await exportXlsxPdf(workbook, { printProfile: 'calc' })).report.pages).toBe(1);
});

it('includes hidden drawing bounds in pagination without painting the object', async () => {
	const workbook = createWorkbook();
	createEditSession(workbook).setCellValue(0, 0, 0, 'Visible');
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'shape',
		anchor: {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 7143750, cy: 285750 },
		},
		shape: {
			kind: 'shape',
			frame: { x: 0, y: 0, width: 7143750, height: 285750 },
			geometry: 'rect',
			hidden: true,
		},
	});
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.pages).toBe(2);
	const pdf = await openPdf(bytes);
	expect((await pdf.page(1)).spans).toEqual([]);
});

it('matches the three Calc pages for the Excel chart families fixture', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-chart-families.xlsx', import.meta.url));
	const { report } = await exportXlsxPdf(await loadXlsx(bytes), { printProfile: 'calc' });
	expect(report.pages).toBe(3);
});

it('keeps fractional authored row heights when Calc saved the workbook', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setPageSetup(0, {
		paperSize: 9,
		margins: { ...PRINT_MARGINS, top: 0.7875, bottom: 0.7875 },
	});
	const rows = Array.from({ length: 26 }, (_, row) => row);
	edit.setRangeValues(
		0,
		{ row: 0, col: 0 },
		rows.map((row) => [row + 1]),
	);
	edit.setRowHeight(0, rows, 28.35);
	const options = { printProfile: 'calc' } as const;
	workbook.properties.application = 'Microsoft Excel';
	expect((await exportXlsxPdf(workbook, options)).report.pages).toBe(1);
	workbook.properties.application = 'LibreOfficeDev/7.3.0';
	const { bytes, report } = await exportXlsxPdf(workbook, options);
	expect(report.pages).toBe(2);
	const pdf = await openPdf(bytes);
	expect((await pdf.page(1)).spans.map(({ text }) => text)).toEqual(['26']);
});

it('prints the complete equation fallback on the drawing page', async () => {
	const bytes = readFileSync(
		new URL('../__fixtures__/excel-equation-native.xlsx', import.meta.url),
	);
	const workbook = await loadXlsx(bytes);
	const { bytes: output, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.pages).toBe(1);
	const pdf = await openPdf(output);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual(['"Type equation here."']);
});
