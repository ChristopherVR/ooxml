// Excel prints automatic rows of wrapped Calibri 11 text at 14.52 pt per line (#710).
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { staticPdfFonts } from '../../pdf/write';
import { fitRowHeights, approximateMeasure } from '../layout/row-autofit';
import { loadXlsx } from '../read';
import { DEFAULT_STYLES, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';
import { pdfGridMetrics } from './print-metrics';

const STYLES = DEFAULT_STYLES.replace(
	'<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
	'<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
		'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>',
);

const linesIn = (row: number) => ((row - 1) % 4) + 1;

/** The issue's repro: column B holds 1 to 4 explicit lines, wrapped, in Calibri 11 on A4. */
async function wrappedRows(count: number, row: (n: number) => string = () => '') {
	const rows = Array.from({ length: count }, (_, i) => {
		const n = i + 1;
		const lines = Array.from(
			{ length: linesIn(n) },
			(_, line) => `Line ${line + 1} of ${linesIn(n)}`,
		).join('\n');
		return (
			`<row r="${n}"${row(n)}><c r="A${n}" t="inlineStr"><is><t>Item ${n}</t></is></c>` +
			`<c r="B${n}" s="1" t="inlineStr"><is><t xml:space="preserve">${lines}</t></is></c></row>`
		);
	}).join('');
	const xml = ws(
		rows,
		'<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/>' +
			'<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="30" customWidth="1"/></cols>',
		'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			'<pageSetup orientation="portrait" paperSize="9"/>',
	);
	return loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }));
}

const rowPoints = async (row?: (n: number) => string) => {
	const workbook = await wrappedRows(4, row);
	const sheet = workbook.sheets[0]!;
	const metrics = pdfGridMetrics(workbook, 0, sheet, staticPdfFonts({}));
	return [0, 1, 2, 3].map((r) => Math.round(metrics.rowHeight(r) * 0.75 * 100) / 100);
};

describe('printed automatic rows with wrapped text (#710)', () => {
	it('prints 14.52 pt per line of Calibri 11', async () => {
		expect(await rowPoints()).toEqual([14.52, 29.04, 43.56, 58.08]);
	});

	it('remeasures a saved height without customHeight for the printer', async () => {
		expect(await rowPoints((n) => ` ht="${linesIn(n) * 15}"`)).toEqual([
			14.52, 29.04, 43.56, 58.08,
		]);
	});

	it('prints an authored row height at the device ratio, not remeasured', async () => {
		// Excel breaks 20 pt authored Calibri 11 rows every 36 rows on A4: 161 units, 19.32 pt.
		expect(await rowPoints((n) => ` ht="${linesIn(n) * 20}" customHeight="1"`)).toEqual([
			19.32, 38.76, 58.08, 77.4,
		]);
	});

	it('keeps the screen line heights for the viewer', async () => {
		const workbook = await wrappedRows(4);
		const heights = fitRowHeights(workbook, 0, [1, 2, 3], approximateMeasure);
		expect([...heights.values()]).toEqual([30, 45, 60]);
	});

	it('spaces the lines of a wrapped cell 14.52 pt apart', async () => {
		const { bytes } = await exportXlsxPdf(await wrappedRows(4));
		const { spans } = await (await openPdf(bytes)).page(0);
		const ys = ['Line 1 of 4', 'Line 2 of 4', 'Line 3 of 4', 'Line 4 of 4'].map(
			(text) => spans.find((span) => span.text === text)!.y,
		);
		for (let i = 1; i < ys.length; i++) expect(Math.abs(ys[i]! - ys[i - 1]!)).toBeCloseTo(14.52, 2);
	});

	it('fits twenty rows on each A4 page, as Excel does', async () => {
		const { bytes, report } = await exportXlsxPdf(await wrappedRows(60));
		expect(report.pages).toBe(3);
		const pdf = await openPdf(bytes);
		for (let page = 0; page < 3; page++) {
			const items = (await pdf.page(page)).spans
				.map(({ text }) => /^Item (\d+)$/u.exec(text)?.[1])
				.filter((n) => n !== undefined)
				.map(Number);
			expect([items[0], items.at(-1)]).toEqual([page * 20 + 1, page * 20 + 20]);
		}
	});
});
