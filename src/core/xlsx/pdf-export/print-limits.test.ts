// An on-screen print preview stops at 1000 pages and one million cells. Excel prints a sheet past
// both, so a PDF export has bounds of its own, larger by default and set by `maxPages` and
// `maxCells`. Page counts are those of Excel's native PDF export.
import { describe, expect, it } from 'vitest';
import { paginateWorksheet } from '../layout/print-layout';
import { loadXlsx } from '../read';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

const text = (ref: string, value = ref) =>
	`<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
const SETUP =
	'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
	'<pageSetup paperSize="9" orientation="portrait"/>';

/** 1001 rows of 409 points, each one a portrait A4 page, each holding text in column A. */
async function tallRows() {
	const rows = Array.from(
		{ length: 1001 },
		(_, i) => `<row r="${i + 1}" ht="409" customHeight="1">${text(`A${i + 1}`)}</row>`,
	);
	return loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml: ws(rows.join(''), '', SETUP) }] }),
	);
}

/**
 * Text in A1 and XFD62 with columns B to XFC hidden: the printed range spans 16384 columns by 62
 * rows, over a million cells, and prints as the two visible columns on two pages.
 */
async function wideRange() {
	const xml = ws(
		`<row r="1">${text('A1')}</row><row r="62">${text('XFD62')}</row>`,
		'<cols><col min="2" max="16383" width="8.7109375" hidden="1" customWidth="1"/></cols>',
		SETUP,
	);
	return loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }] }));
}

describe('PDF export past the preview limits', () => {
	it('prints a sheet of more than 1000 pages within maxPages', async () => {
		const workbook = await tallRows();
		expect(() => paginateWorksheet(workbook, 0)).toThrow('at most 1000 pages');
		expect((await exportXlsxPdf(workbook)).report.pages).toBe(1001);
		expect((await exportXlsxPdf(workbook, { maxPages: Infinity })).report.pages).toBe(1001);
	});

	it('names maxPages when a sheet prints more pages', async () => {
		const workbook = await tallRows();
		await expect(exportXlsxPdf(workbook, { maxPages: 1000 })).rejects.toThrow(
			'The sheet prints 1001 pages, more than maxPages (1000).',
		);
	});

	it('prints a range of more than one million cells within maxCells', async () => {
		const workbook = await wideRange();
		expect(() => paginateWorksheet(workbook, 0)).toThrow('at most one million cells');
		expect((await exportXlsxPdf(workbook)).report.pages).toBe(2);
	});

	it('names maxCells when a sheet prints more cells', async () => {
		await expect(exportXlsxPdf(await wideRange(), { maxCells: 1_000_000 })).rejects.toThrow(
			'The sheet prints 1015808 cells, more than maxCells (1000000).',
		);
	});

	it.each([Number.NaN, -1, 0, 1.5, -Infinity])(
		'rejects maxPages and maxCells of %s',
		async (bad) => {
			const workbook = await tallRows();
			await expect(exportXlsxPdf(workbook, { maxPages: bad })).rejects.toThrow(
				`maxPages must be a positive integer or Infinity, not ${bad}.`,
			);
			await expect(exportXlsxPdf(workbook, { maxCells: bad })).rejects.toThrow(
				`maxCells must be a positive integer or Infinity, not ${bad}.`,
			);
			expect(() => paginateWorksheet(workbook, 0, undefined, { maxPages: bad })).toThrow(
				'maxPages must be a positive integer',
			);
		},
	);

	it('cuts overflowing text before failing on the bound', async () => {
		// The text in A1 overflows across the columns of further pages; without it the sheet
		// prints one page.
		const xml = ws(`<row r="1">${text('A1', 'x'.repeat(300))}</row>`, '', SETUP);
		const workbook = await loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }] }));
		const pages = (await exportXlsxPdf(workbook)).report.pages;
		expect(pages).toBeGreaterThan(1);
		const { report } = await exportXlsxPdf(workbook, { maxPages: pages - 1 });
		expect(report.pages).toBe(1);
		expect(report.notes.join(' ')).toContain('Text overflowing past the last used column was cut');
	});
});
