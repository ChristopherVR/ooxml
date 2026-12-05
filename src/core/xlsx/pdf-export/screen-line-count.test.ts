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

/** Each string of the column with the number of lines the PDF draws it in, in row order. */
async function drawnLines(width: Width, fonts: readonly PdfFontFile[] = CALIBRI_METRICS) {
	const { workbook, strings } = await column(width);
	const { bytes } = await exportXlsxPdf(workbook, { fonts });
	const pdf = await openPdf(bytes);
	const lines: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++) {
		const { spans } = await pdf.page(index);
		lines.push(...[...spans].sort((a, b) => a.y - b.y || a.x - b.x).map(({ text }) => text.trim()));
	}
	let next = 0;
	return strings.map((text) => {
		let drawn = lines[next++] ?? '';
		let count = 1;
		while (drawn !== text && next < lines.length && text.startsWith(drawn)) {
			drawn = `${drawn} ${lines[next++]}`;
			count++;
		}
		expect(drawn).toBe(text);
		return [text, count] as const;
	});
}

describe('printed line count of automatic wrapped rows (#752)', () => {
	it('wraps every string of the issue on screen as Excel does', async () => {
		// Excel measures with Calibri's whole-pixel advances at its 15 px em against the column less
		// a margin that grows with the text, so it wraps a few pixels earlier than the font's own
		// advances would, more in wider columns.
		for (const width of [10, 16, 24] as const)
			expect(await firstWrapped(width)).toBe(EXCEL_FIRST_WRAPPED[width]);
	});

	it('prints a two-line row around the one line of text the printer lays out', async () => {
		const { workbook } = await column(16);
		const { bytes } = await exportXlsxPdf(workbook, { fonts: CALIBRI_METRICS });
		const { spans } = await (await openPdf(bytes)).page(0);
		const baseline = (text: string) => spans.find((span) => span.text === text)?.y ?? NaN;
		// Row 6 prints one line high, rows 7 and 8 two lines high, each with one line of text at the
		// bottom. Row positions snap to the printer's device units, so the pitch is within a fifth
		// of a point.
		const rows = ['omicron harbour', 'meadow orchard', 'omicron omicron', 'meadow harbour'];
		const [a, b, c, d] = rows.map(baseline) as [number, number, number, number];
		expect(Math.abs(b - a - 14.52)).toBeLessThan(0.2);
		expect(Math.abs(c - b - 29.04)).toBeLessThan(0.2);
		expect(Math.abs(d - c - 29.04)).toBeLessThan(0.2);
	});

	it('breaks the printed text where the printer of Excel does', async () => {
		// Excel's printed text starts breaking at `alpha alpha gamma` (116.67 px) in the 112 px
		// column, while rows 7 to 20 already print two lines high.
		const drawn = await drawnLines(16);
		const first = drawn.findIndex(([, lines]) => lines > 1);
		expect(drawn[first]?.[0]).toBe('alpha alpha gamma');
		expect(drawn.slice(first).every(([, lines]) => lines === 2)).toBe(true);
	});

	it('never draws more lines than the row holds, whatever face draws them', async () => {
		for (const fonts of [CALIBRI_METRICS, []])
			for (const width of [10, 16, 24] as const) {
				const rows = await printedRows(width, fonts);
				const drawn = await drawnLines(width, fonts);
				for (const [index, [text, lines]] of drawn.entries())
					expect([text, rows[index]![1] / 14.52 >= lines]).toEqual([text, true]);
			}
	});
});
