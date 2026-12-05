// Excel prints an automatic wrapped row with the line count it found on screen (#752).
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { staticPdfFonts, type PdfFontFile } from '../../pdf/write';
import { loadXlsx } from '../read';
import { DEFAULT_STYLES, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';
import { pdfGridMetrics } from './print-metrics';

const STYLES = DEFAULT_STYLES.replace(
	'<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
	'<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
		'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>',
);

/** A face with Calibri's advance widths (Carlito, renamed), supplied as Calibri. */
const CALIBRI_METRICS: PdfFontFile[] = [
	{
		family: 'Calibri',
		data: readFileSync(
			new URL(
				'../../docx/pdf-export/__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf',
				import.meta.url,
			),
		),
	},
];

/** The issue's strings in row order: their Calibri 11 widths step by about 1 px. */
const STRINGS = {
	10: 'delta iota, beta beta, beta west, alpha iota, beta delta, alpha zeta, beta theta, alpha beta, alpha west, beta sigma, alpha delta, alpha theta, alpha alpha, alpha north, alpha sigma, epsilon zeta, alpha kappa',
	16: 'omicron upsilon, gamma omicron, epsilon meadow, gamma meadow, omicron harbour, meadow orchard, omicron omicron, meadow harbour, omicron meadow, alpha alpha alpha, alpha alpha south, meadow meadow, alpha alpha kappa, alpha beta epsilon, alpha beta gamma, alpha alpha willow, alpha alpha omega, alpha beta orchard, alpha alpha granite, alpha alpha epsilon, alpha alpha gamma, alpha gamma north, alpha alpha orchard, alpha gamma kappa, alpha alpha harbour, alpha alpha omicron, alpha gamma willow, alpha epsilon omega, alpha alpha meadow',
	24: 'gamma gamma omega, alpha omicron harbour, alpha omicron omicron, alpha meadow harbour, alpha omicron meadow, gamma omicron omega, gamma gamma orchard, alpha meadow meadow, gamma gamma omicron, gamma epsilon meadow, gamma upsilon meadow, gamma gamma meadow, gamma omicron harbour, gamma meadow orchard, gamma omicron omicron, gamma meadow harbour, gamma omicron meadow, epsilon meadow meadow, gamma meadow meadow, lambda meadow meadow, omicron meadow harbour',
} as const;
type Width = keyof typeof STRINGS;

/** Excel's shortest string on two lines in each column (`Rows(n).RowHeight` after loading). */
const EXCEL_FIRST_WRAPPED: Record<Width, string> = {
	10: 'beta theta',
	16: 'omicron omicron',
	24: 'epsilon meadow meadow',
};

/** The issue's sheet: column A `width` wide with wrap text, one string per automatic row. */
async function column(width: Width) {
	const strings = STRINGS[width].split(', ');
	const rows = strings
		.map(
			(text, i) =>
				`<row r="${i + 1}"><c r="A${i + 1}" s="1" t="inlineStr"><is><t>${text}</t></is></c></row>`,
		)
		.join('');
	const xml = ws(
		rows,
		`<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="${width}" customWidth="1"/></cols>`,
		'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const workbook = await loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }),
	);
	return { workbook, strings };
}

/** Each row's string and printed height in points. */
async function printedRows(width: Width, fonts: readonly PdfFontFile[] = CALIBRI_METRICS) {
	const { workbook, strings } = await column(width);
	const metrics = pdfGridMetrics(workbook, 0, workbook.sheets[0]!, staticPdfFonts({ fonts }));
	return strings.map(
		(text, row) => [text, Math.round(metrics.rowHeight(row) * 0.75 * 100) / 100] as const,
	);
}

/** The first string printed two lines high, checking the rows before it print one line high. */
async function firstWrapped(width: Width) {
	const rows = await printedRows(width);
	const index = rows.findIndex(([, points]) => points !== 14.52);
	const end = index < 0 ? rows.length : index;
	expect(rows.slice(end).map(([, points]) => points)).toEqual(rows.slice(end).map(() => 29.04));
	return rows[end]?.[0];
}

describe('printed line count of automatic wrapped rows (#752)', () => {
	it('counts the lines on the screen column, not the wider printed one', async () => {
		// Measured on the printed column, about 7% wider, these rows fit on one line.
		expect(await firstWrapped(10)).toBe('alpha west');
		expect(await firstWrapped(16)).toBe('alpha alpha south');
	});

	it('never wraps a row that Excel keeps on one line', async () => {
		for (const width of [10, 16, 24] as const) {
			const rows = await printedRows(width);
			const excel = rows.findIndex(([text]) => text === EXCEL_FIRST_WRAPPED[width]);
			expect(rows.slice(0, excel).every(([, points]) => points === 14.52)).toBe(true);
		}
		// Excel wraps a few pixels earlier, more in wider columns (hinted screen advances); with
		// the font's own advances every string still fits the 168 px screen column.
		expect(await firstWrapped(24)).toBeUndefined();
	});

	it('prints a two-line row around the one line of text the printer lays out', async () => {
		const { workbook } = await column(16);
		const { bytes } = await exportXlsxPdf(workbook, { fonts: CALIBRI_METRICS });
		const { spans } = await (await openPdf(bytes)).page(0);
		const baseline = (text: string) => spans.find((span) => span.text === text)?.y ?? NaN;
		// Row 10 prints one line high, rows 11 and 12 two lines high, each with one line of text.
		const rows = ['alpha alpha alpha', 'alpha alpha south', 'meadow meadow'].map(baseline);
		// Row positions snap to the printer's device units, so the pitch is within a fifth of a point.
		expect(Math.abs(rows[1]! - rows[0]! - 29.04)).toBeLessThan(0.2);
		expect(Math.abs(rows[2]! - rows[1]! - 29.04)).toBeLessThan(0.2);
	});

	it('counts the lines of a substituted face with its own widths', async () => {
		// Without the font, the wider substitute breaks these on the screen column already.
		const rows = new Map(await printedRows(16, []));
		expect([rows.get('omicron upsilon'), rows.get('meadow orchard')]).toEqual([14.52, 29.04]);
	});
});
