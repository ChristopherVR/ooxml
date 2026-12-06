// Excel prints a remeasured row at its screen pixels times the device ratio of the sheet's default
// font, as a whole: a row of four 17 px lines of Arial 10 in a Calibri 11 sheet is 68 px on the
// screen and prints 411 units of 600 dpi (49.32 pt), not four printed lines of 12.75 pt (#752).
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { staticPdfFonts } from '../../pdf/write';
import { loadXlsx } from '../read';
import { HEAD, X, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';
import { pdfGridMetrics } from './print-metrics';

/** Font 0 is the default Calibri 11; style 1 wraps Arial 10. */
const STYLES =
	`${HEAD}<styleSheet xmlns="${X}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>` +
	'<font><sz val="10"/><name val="Arial"/></font></fonts>' +
	'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
	'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
	'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2">' +
	'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
	'<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment wrapText="1"/></xf>' +
	'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

/** `count` rows holding `lines(n)` explicit lines of wrapped Arial 10 in column B. */
async function wrappedRows(count: number, lines: (n: number) => number, margins: string) {
	const rows = Array.from({ length: count }, (_, i) => {
		const n = i + 1;
		const text = Array.from({ length: lines(n) }, (_, k) => `Line ${k + 1}`).join('\n');
		return (
			`<row r="${n}"><c r="A${n}" t="inlineStr"><is><t>Item ${n}</t></is></c>` +
			`<c r="B${n}" s="1" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c></row>`
		);
	}).join('');
	const xml = ws(
		rows,
		'<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/>' +
			'<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="30" customWidth="1"/></cols>',
		`<pageMargins left="0.7" right="0.7" ${margins} header="0.3" footer="0.3"/>` +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	return loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }));
}

describe('printed height of remeasured rows (#752)', () => {
	it('prints the whole row at the device ratio of the default font', async () => {
		const book = await wrappedRows(4, (n) => n, 'top="0.75" bottom="0.75"');
		const metrics = pdfGridMetrics(book, 0, book.sheets[0]!, staticPdfFonts({}));
		const points = [0, 1, 2, 3].map((r) => Math.round(metrics.rowHeight(r) * 0.75 * 100) / 100);
		// Excel prints these rows 14.52, 24.60, 36.98 and 49.32 pt high. The 34 and 51 px rows give
		// 206 and 309 units here (24.72 and 37.08 pt); Excel's PDF shows about one unit less, which
		// this model does not reproduce yet.
		expect(points).toEqual([14.52, 24.72, 37.08, 49.32]);
	});

	it('breaks the pages where Excel breaks them', async () => {
		// Excel: HPageBreaks at rows 15 and 29 (14 rows of 49.32 pt on a 700 pt page, not 13 of 51).
		const book = await wrappedRows(40, () => 4, 'top="0.985" bottom="0.985"');
		const pdf = await openPdf((await exportXlsxPdf(book)).bytes);
		const first: number[] = [];
		for (let index = 0; index < pdf.pageCount; index++) {
			const items = (await pdf.page(index)).spans
				.map(({ text }) => /^Item (\d+)$/.exec(text)?.[1])
				.filter((n) => n !== undefined)
				.map(Number);
			first.push(Math.min(...items));
		}
		expect(first.slice(0, 3)).toEqual([1, 15, 29]);
	});
});
