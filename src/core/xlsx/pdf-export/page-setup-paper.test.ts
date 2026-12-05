// A pageSetup without paperSize means Letter, the schema default: Excel reports
// PageSetup.PaperSize = 1 for such a sheet and breaks its pages for Letter (rows 1-47 on the first
// page of the sheet below), while a sheet with no pageSetup takes the printer's paper (rows 1-50
// on A4).
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadXlsx } from '../read';
import { miniPackage, roundTrip, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

const MARGINS =
	'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';

const ROWS = Array.from(
	{ length: 120 },
	(_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c></row>`,
).join('');

const sheet = (setup: string, before = '') => ws(ROWS, before, MARGINS + setup);

async function firstPage(setup: string, before = '') {
	const bytes = await miniPackage({ sheets: [{ name: 'Sheet1', xml: sheet(setup, before) }] });
	const book = await loadXlsx(bytes);
	const pdf = await exportXlsxPdf(book, { defaultPaperSize: 9 });
	const page = await (await openPdf(pdf.bytes)).page(0);
	const rows = page.spans.map(({ text }) => Number(text)).filter(Number.isFinite);
	return {
		width: Math.round(page.width),
		height: Math.round(page.height),
		last: Math.max(...rows),
	};
}

describe('the paper of a pageSetup without paperSize', () => {
	it('is Letter, not the default paper', async () => {
		expect(await firstPage('<pageSetup orientation="portrait"/>')).toEqual({
			width: 612,
			height: 792,
			last: 47,
		});
	});

	it('stays the default paper without pageSetup or with paperSize 0', async () => {
		const a4 = { width: 595, height: 842, last: 50 };
		expect(await firstPage('')).toEqual(a4);
		expect(await firstPage('<pageSetup paperSize="0" orientation="portrait"/>')).toEqual(a4);
	});

	it('is the default paper for a Letter sheet fit to pages, as in the PDF of Excel', async () => {
		// Excel: Pages.Count counts Letter pages, but its PDF has the pages of the same sheet on A4.
		const fit = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>';
		const a4 = { width: 595, height: 842, last: 50 };
		expect(await firstPage('<pageSetup orientation="portrait" fitToHeight="0"/>', fit)).toEqual(a4);
		expect(
			await firstPage('<pageSetup paperSize="1" orientation="portrait" fitToHeight="0"/>', fit),
		).toEqual(a4);
	});

	it('saves the pageSetup unchanged', async () => {
		const bytes = await miniPackage({
			sheets: [{ name: 'Sheet1', xml: sheet('<pageSetup orientation="portrait"/>') }],
		});
		const { part } = await roundTrip(bytes);
		const xml = (await part('xl/worksheets/sheet1.xml')) ?? '';
		expect(xml).toContain('<pageSetup orientation="portrait"/>');
	});
});
