import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { staticPdfFonts } from '../../pdf/write';
import { parseTrueType } from '../../text/truetype/parse';
import { writeSfnt } from '../../text/truetype/sfnt-write';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { NS } from '../../xml';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { putCell } from '../cells';
import { PRINT_MARGINS } from '../layout/print-layout';
import { shapeSvg } from '../layout/shape-view';
import { loadXlsx } from '../read';
import { parseStyles } from '../read/styles';
import { parseTheme } from '../read/theme';
import { createWorkbook } from '../workbook';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { pivotValueKey } from '../pivot/data';
import { calcHiddenDates } from './calc-pivot-refresh';
import { exportXlsxPdf } from './index';
import { pdfGridMetrics } from './print-metrics';

it('overpaints Calc clipping borders until worksheet text extends beyond them', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setBorders(0, parseRange('A1')!, 'right', { style: 'thick', color: { rgb: 'FF0000' } });
	const rightFrame = async (text: string) => {
		edit.setCellValue(0, 0, 0, text);
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		const page = await (await openPdf(bytes)).page(0);
		return page.rules.filter(
			({ stroked, lineWidth, x0, x1 }) => stroked && lineWidth >= 1.9 && x0 === x1,
		);
	};
	expect(await rightFrame('Fits')).toHaveLength(2);
	expect(await rightFrame('This text extends past the single cell')).toHaveLength(1);
});

it('ends the Calc frame strokes at a horizontal page split', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const area = parseRange('A1:D1')!;
	edit.setCellValue(0, 0, 0, 'Left');
	edit.setCellValue(0, 0, 3, 'Right');
	edit.setBorders(0, area, 'bottom', { style: 'thick', color: { rgb: 'FF0000' } });
	edit.setPageSetup(0, { printArea: area });
	edit.setPageBreak(0, 'col', 2);
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.pages).toBe(2);
	const pdf = await openPdf(bytes);
	const border = async (index: number) =>
		(await pdf.page(index)).rules.find(({ stroked, color }) => stroked && color === '#ff0000');
	const first = await border(0);
	const second = await border(1);
	if (!first || !second) throw new Error('Expected the border on both pages');
	expect(second.x0 - first.x0).toBeCloseTo(first.lineWidth / 2, 3);
	expect(second.x1 - first.x1).toBeCloseTo(first.lineWidth / 2, 3);
});

it('renders Excel hairlines as tenth-point solid strokes in the Calc profile', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Hairline');
	edit.setBorders(0, parseRange('A1')!, 'top', { style: 'hair', color: { rgb: 'FF0000' } });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	const strokes = page.rules.filter(({ stroked }) => stroked);
	expect(strokes).toHaveLength(1);
	expect(strokes[0]?.lineWidth).toBeCloseTo(0.1, 4);
	expect(strokes[0]?.dash ?? []).toEqual([]);
});

it('overpaints a vertical Calc frame with the lower horizontal border', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const edge = parseRange('A1:A2')!;
	edit.setCellValue(0, 0, 0, 'Frame');
	edit.setCellValue(0, 1, 1, 'Inside');
	edit.setBorders(0, edge, 'right', { style: 'thick', color: { rgb: '00AA00' } });
	edit.setBorders(0, edge, 'top', { style: 'thin', color: { rgb: 'FF0000' } });
	edit.setBorders(0, edge, 'bottom', { style: 'double', color: { rgb: '0000FF' } });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { rules } = await (await openPdf(bytes)).page(0);
	const colors = rules.filter(({ stroked }) => stroked).map(({ color }) => color);
	expect(colors[0]).toBe('#ff0000');
	expect(colors[1]).toBe('#00aa00');
	expect(colors.slice(2)).not.toContain('#00aa00');
	expect(colors[2]).toBe('#0000ff');
});

it('joins unequal Calc border widths at a cell corner', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Thin');
	edit.setCellValue(0, 1, 0, 'Thick');
	edit.setBorders(0, parseRange('A1')!, 'right', { style: 'thin', color: { rgb: 'FF0000' } });
	edit.setBorders(0, parseRange('A2')!, 'right', { style: 'thick', color: { rgb: '00AA00' } });
	edit.setBorders(0, parseRange('A1')!, 'bottom', { style: 'thin', color: { rgb: '0000FF' } });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { rules } = await (await openPdf(bytes)).page(0);
	const thin = rules.find(({ stroked, color }) => stroked && color === '#ff0000')!;
	const thick = rules.find(({ stroked, color }) => stroked && color === '#00aa00')!;
	const branch = rules.find(({ stroked, color }) => stroked && color === '#0000ff')!;
	expect(thin.y1).toBeCloseTo(branch.y0, 4);
	expect(thick.y0).toBeCloseTo(branch.y0 - branch.lineWidth / 2, 4);
	expect(branch.x1).toBeCloseTo(thick.x0 + thin.lineWidth / 2, 4);
});

it('maps explicit Excel row heights to the Calc print grid', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setRowHeight(0, [0, 1], 15.75);
	edit.setCellValue(0, 0, 0, 'First');
	edit.setCellValue(0, 1, 0, 'Second');
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	const first = spans.find(({ text }) => text === 'First');
	const second = spans.find(({ text }) => text === 'Second');
	if (!first || !second) throw new Error('Expected text from both fixed-height rows');
	expect(second.y - first.y).toBeCloseTo(15.7323, 2);
	for (const position of [first.x, first.y, second.y]) {
		const millipoints = position * 1000;
		expect(millipoints).toBeCloseTo(Math.round(millipoints), 3);
	}
});

it('truncates each Calc-authored row to the printer grid', async () => {
	const workbook = createWorkbook();
	workbook.properties.application = 'LibreOffice';
	const edit = createEditSession(workbook);
	edit.setRowHeight(0, [0, 1, 2], 12.75);
	for (const [row, label] of ['First', 'Second', 'Third'].entries())
		edit.setCellValue(0, row, 0, label);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	const first = spans.find(({ text }) => text === 'First');
	const third = spans.find(({ text }) => text === 'Third');
	if (!first || !third) throw new Error('Expected text from both Calc rows');
	expect(third.y - first.y).toBeCloseTo((2 * 449 * 72) / 2540, 3);
});

it('converts authored Calc default and individual column widths alike', async () => {
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: 'Calibri', size: 11 };
	workbook.sheets[0]!.defaultColWidth = 8.70703125;
	const edit = createEditSession(workbook);
	edit.setColumnWidth(0, [1], 8.70703125);
	for (const [col, label] of ['First', 'Second', 'Third'].entries())
		edit.setCellValue(0, 0, col, label);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	const first = spans.find(({ text }) => text === 'First');
	const second = spans.find(({ text }) => text === 'Second');
	const third = spans.find(({ text }) => text === 'Third');
	if (!first || !second || !third) throw new Error('Expected text from all three columns');
	expect(second.x - first.x).toBeCloseTo(48.274, 2);
	expect(third.x - second.x).toBeCloseTo(48.274, 2);
});

it('aligns an explicit Calc line break at the same bottom baseline as adjacent text', async () => {
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: 'Fixture', size: 10 };
	const edit = createEditSession(workbook);
	edit.setRowHeight(0, [0], 30);
	edit.setCellValue(0, 0, 0, 'A\r\nB');
	edit.setCellValue(0, 0, 1, 'AA');
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Fixture', data: syntheticTrueType() }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	const last = spans.find(({ text }) => text === 'B');
	const adjacent = spans.find(({ text }) => text === 'AA');
	if (!last || !adjacent) throw new Error('Expected text on both cells’ bottom baselines');
	expect(last.y).toBeCloseTo(adjacent.y, 3);
});

it('prints a blank row at the Calc default when an imported sheet omits its format', async () => {
	const workbook = await loadXlsx(
		await miniPackage({
			sheets: [{ name: 'Rows', xml: ws('<row r="2"><c r="A2"><v>2</v></c></row>') }],
		}),
	);
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 2, 0, 3);
	edit.setRowHeight(0, [1, 2], 15);
	const print = async () => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		return (await (await openPdf(bytes)).page(0)).spans.find(({ text }) => text === '2')?.y;
	};
	const implicit = await print();
	edit.setRowHeight(0, [0], 15);
	const explicit = await print();
	if (implicit === undefined || explicit === undefined)
		throw new Error('Expected both print spans');
	expect(explicit - implicit).toBeCloseTo(2.211, 2);
});

it('prints Calc text decorations using the embedded font metrics', async () => {
	const bare = parseTrueType(syntheticTrueType());
	if (!bare) throw new Error('Expected the test font');
	const tables = [...bare.tables].map(
		([tag, { offset, length }]) => [tag, bare.data.slice(offset, offset + length)] as const,
	);
	const post = new Uint8Array(32);
	const postView = new DataView(post.buffer);
	postView.setUint32(0, 0x00030000);
	postView.setInt16(8, -106);
	postView.setInt16(10, 74);
	const os2 = new Uint8Array(78);
	const os2View = new DataView(os2.buffer);
	os2View.setInt16(26, 49);
	os2View.setInt16(28, 260);
	const data = writeSfnt([...tables, ['post', post] as const, ['OS/2', os2] as const].sort());
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: 'Fixture', size: 10, underline: 'single', strike: true };
	createEditSession(workbook).setCellValue(0, 0, 0, 'AB');
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Fixture', data }],
	});
	const { spans, rules } = await (await openPdf(bytes)).page(0);
	const baseline = spans[0]?.y;
	const strokes = rules.filter(({ stroked }) => stroked);
	if (baseline === undefined || strokes.length !== 2) throw new Error('Expected both decorations');
	expect(strokes[0]?.lineWidth).toBeCloseTo(0.794, 3);
	expect(strokes[0]!.y0 - baseline).toBeCloseTo(1.502, 2);
	expect(strokes[1]?.lineWidth).toBeCloseTo(0.51, 3);
	expect(strokes[1]!.y0 - baseline).toBeCloseTo(-2.409, 2);
});

it('recomputes an automatically sized Calc row with a saved thick border flag', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	sheet.defaultRowHeight = 14.5;
	sheet.rowInfo.set(0, { height: 15, thickBot: true });
	createEditSession(workbook).setCellValue(0, 0, 0, 'Heading');
	const metrics = pdfGridMetrics(workbook, 0, sheet, staticPdfFonts({}), true);
	expect(metrics.printRowHeight?.(0)).toBe(metrics.printRowHeight?.(1));
	expect(sheet.rowInfo.get(0)?.height).toBe(15);
});

it('remeasures imported automatic rows saved below the default height', async () => {
	const workbook = createWorkbook();
	workbook.properties.application = 'Microsoft Excel';
	const sheet = workbook.sheets[0]!;
	sheet.defaultRowHeight = 15;
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'First');
	edit.setCellValue(0, 1, 0, 'Second');
	sheet.rowInfo.set(0, { height: 12.75 });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	const first = spans.find(({ text }) => text === 'First');
	const second = spans.find(({ text }) => text === 'Second');
	if (!first || !second) throw new Error('Expected text from both automatic rows');
	expect(second.y - first.y).toBeCloseTo(14.995, 2);
	expect(sheet.rowInfo.get(0)?.height).toBe(12.75);
});

it('uses display line metrics for an imported automatic wrapped row', () => {
	const workbook = createWorkbook();
	workbook.properties.application = 'Microsoft Excel';
	workbook.styles[0]!.font = { name: 'Fixture', size: 11 };
	workbook.styles[0]!.alignment = { wrapText: true };
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, { value: 'A\nB' });
	sheet.rowInfo.set(0, { height: 30 });
	const fonts = staticPdfFonts({ fonts: [{ family: 'Fixture', data: syntheticTrueType() }] });
	const metrics = pdfGridMetrics(workbook, 0, sheet, fonts, true);
	expect(metrics.rowHeight(0) * 0.75).toBeCloseTo(23.85, 3);
	expect(sheet.rowInfo.get(0)?.height).toBe(30);
});

it('fits automatic Calc color-scale rows to the reference display', () => {
	const workbook = createWorkbook();
	workbook.properties.application = 'LibreOffice 26.8';
	workbook.styles[0]!.font = { name: 'Fixture', size: 10 };
	const sheet = workbook.sheets[0]!;
	sheet.defaultRowHeight = 11.5;
	putCell(sheet, 0, 0, { value: 1 });
	putCell(sheet, 1, 0, { value: 2 });
	sheet.rowInfo.set(1, { height: 11.5, customHeight: true });
	sheet.conditionalFormats.push({
		ranges: [parseRange('A1:A2')!],
		rules: [
			{
				type: 'colorScale',
				thresholds: [{ type: 'min' }, { type: 'max' }],
				colors: [{ rgb: '000000' }, { rgb: 'FFFFFF' }],
				priority: 1,
			},
		],
	});
	const fonts = staticPdfFonts({ fonts: [{ family: 'Fixture', data: syntheticTrueType() }] });
	const original = pdfGridMetrics(workbook, 0, sheet, fonts, true);
	const highDpi = pdfGridMetrics(workbook, 0, sheet, fonts, true, undefined, 96 / 144);
	expect(original.rowHeight(0) * 0.75).toBeCloseTo(11.5);
	expect(highDpi.rowHeight(0) * 0.75).toBeCloseTo(12);
	expect(highDpi.rowHeight(1) * 0.75).toBeCloseTo(11.5);
});

it('remeasures automatic wrapped Calc rows at the configured display DPI', () => {
	const workbook = createWorkbook();
	workbook.properties.application = 'LibreOffice 26.8';
	workbook.styles[0]!.font = { name: 'Fixture', size: 10 };
	workbook.styles[0]!.alignment = { wrapText: true };
	const sheet = workbook.sheets[0]!;
	sheet.defaultRowHeight = 11.5;
	putCell(sheet, 0, 0, { value: 'A' });
	putCell(sheet, 1, 0, { value: 'B' });
	sheet.rowInfo.set(0, { height: 11.5 });
	sheet.rowInfo.set(1, { height: 11.5, customHeight: true });
	const fonts = staticPdfFonts({ fonts: [{ family: 'Fixture', data: syntheticTrueType() }] });
	const standard = pdfGridMetrics(workbook, 0, sheet, fonts, true);
	const highDpi = pdfGridMetrics(workbook, 0, sheet, fonts, true, undefined, 96 / 144);
	expect(standard.rowHeight(0) * 0.75).toBeCloseTo(11.5);
	expect(highDpi.rowHeight(0) * 0.75).toBeCloseTo(12);
	expect(highDpi.rowHeight(1) * 0.75).toBeCloseTo(11.5);
});

it('fills adjacent Calc cells in one path when they share a background', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'First');
	edit.setCellValue(0, 0, 1, 'Second');
	edit.applyStyle(0, [parseRange('A1:B1')!], {
		fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FF0000' } },
	});
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const doc = await PdfDocument.open(bytes);
	const stream = await doc.resolve(doc.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the Calc page content');
	const content = new TextDecoder().decode(await doc.streamBytes(stream));
	expect(content).toMatch(/1 0 0 rg\n[^\n]+ re\n[^\n]+ re\nf/u);
});

it('positions scaled Calc headers and footers on the zoomed twip grid', async () => {
	const workbook = createWorkbook();
	createEditSession(workbook).setPageSetup(0, {
		paperSize: 1,
		scale: 90,
		margins: { ...PRINT_MARGINS, header: 0.7875, footer: 0.7875 },
		header: '&C&"Fixture,Regular"&12A',
		footer: '&C&"Fixture,Regular"&12B',
	});
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Fixture', data: syntheticTrueType() }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.find(({ text }) => text === 'A')?.y).toBeCloseTo(65.34, 3);
	expect(spans.find(({ text }) => text === 'B')?.y).toBeCloseTo(733.005, 3);
});

it('keeps the Calc header advance when drawing a locally substituted face', async () => {
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: 'Fixture', size: 10 };
	createEditSession(workbook).setPageSetup(0, { header: '&L&"Unavailable,Normál"&10CB' });
	const { bytes, report } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [
			{ family: 'Fixture', data: syntheticTrueType([[67, 2]]) },
			{ family: 'DejaVu Sans', data: syntheticTrueType([[67, 1]]) },
		],
	});
	expect(report.embeddedFonts).toContain('DejaVu Sans');
	const doc = await PdfDocument.open(bytes);
	const stream = await doc.resolve(doc.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the header content');
	const content = new TextDecoder().decode(await doc.streamBytes(stream));
	expect(content).toMatch(/\/E0 13\.333333 Tf[^\n]+\[<0001> -100 <0002>\] TJ/u);
});

it.each([
	[37, 4.101, 4.405],
	[97, 10.696, 11.603],
])('prints Calc cell glyphs at scaled font sizes for %i%% zoom', async (scale, small, large) => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setPageSetup(0, { scale });
	for (const [index, size] of [11, 12].entries()) {
		edit.setCellValue(0, index, 0, `Size ${size}`);
		edit.applyStyle(0, [parseRange(`A${index + 1}`)!], { font: { size } });
	}
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.find(({ text }) => text === 'Size 11')?.fontSize).toBeCloseTo(small, 3);
	expect(spans.find(({ text }) => text === 'Size 12')?.fontSize).toBeCloseTo(large, 3);
});

it.each([
	[100, 0.511811024, 37.814],
	[37, 0.7, 50.752],
])('positions the Calc worksheet origin at %i%% in whole print units', async (scale, left, x) => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Cell text');
	edit.setPageSetup(0, { scale, margins: { ...PRINT_MARGINS, left } });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.find(({ text }) => text === 'Cell text')?.x).toBeCloseTo(x, 3);
});

it('aligns centered Calc cell text on the printer grid', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Centered');
	edit.applyStyle(0, [parseRange('A1')!], { alignment: { horizontal: 'center' } });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	const label = spans.find(({ text }) => text === 'Centered');
	if (!label) throw new Error('Expected centered text');
	const deviceUnits = ((label.x - PRINT_MARGINS.left * 72) * 2540) / 72;
	expect(deviceUnits).toBeCloseTo(Math.round(deviceUnits), 1);
});

it('centers a scaled Calc title using its unrounded font size', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const normal = workbook.styles[0]!;
	workbook.styles.push({
		...normal,
		font: { name: 'Arial', size: 20 },
		alignment: { horizontal: 'center' },
	});
	sheet.merges.push(parseRange('A1:H1')!);
	putCell(sheet, 0, 0, { value: 'Center this long title across eight columns', styleId: 1 });
	createEditSession(workbook).setPageSetup(0, { scale: 80 });
	const font = readFileSync(
		new URL(
			'../../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
			import.meta.url,
		),
	);
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Arial', data: font }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans).toHaveLength(1);
	expect(spans[0]?.x).toBeCloseTo(56.353, 3);
});

it('positions scaled Calc baselines for bottom and center alignment', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const normal = workbook.styles[0]!;
	workbook.styles.push({ ...normal, font: { name: 'Arial', size: 11 } });
	workbook.styles.push({ ...workbook.styles[1]!, alignment: { vertical: 'center' } });
	sheet.rowInfo.set(0, { height: 29, customHeight: true });
	putCell(sheet, 0, 0, { value: 'Bottom', styleId: 1 });
	putCell(sheet, 0, 1, { value: 'Center', styleId: 2 });
	createEditSession(workbook).setPageSetup(0, { scale: 37 });
	const font = readFileSync(
		new URL(
			'../../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
			import.meta.url,
		),
	);
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Arial', data: font }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.map(({ text }) => text)).toEqual(['Bottom', 'Center']);
	expect(spans[0]?.y).toBeCloseTo(63.359, 3);
	expect(spans[1]?.y).toBeCloseTo(60.653, 3);
});

it('embeds supplied fonts requested by their localized Chinese family names', async () => {
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: '宋体', size: 11 };
	createEditSession(workbook).setCellValue(0, 0, 0, 'AB');
	const { bytes, report } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'SimSun', data: syntheticTrueType() }],
	});
	expect(report.embeddedFonts).toContain('SimSun');
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans[0]?.text).toBe('AB');
});

it('centers the Calc worksheet on a zoomed print page in whole document twips', async () => {
	const workbook = createWorkbook();
	workbook.styles[0]!.font = { name: 'Calibri', size: 11 };
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Centered sheet');
	edit.setColumnWidth(0, [0], 93.56);
	edit.setPageSetup(0, {
		paperSize: 9,
		scale: 97,
		margins: { ...PRINT_MARGINS, left: 0.75, right: 0.5 },
	});
	edit.setPrintOptions(0, { horizontalCentered: true });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.find(({ text }) => text === 'Centered sheet')?.x).toBeCloseTo(55.706, 2);
});

it('measures right-aligned Calc text at its worksheet font size', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles[0]!.font = { name: 'Fixture', size: 11 };
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'AAAA');
	edit.setCellValue(0, 1, 0, 'BBBB');
	edit.applyStyle(0, [parseRange('A2')!], { alignment: { horizontal: 'right' } });
	const fonts = [{ family: 'Fixture', data: syntheticTrueType() }];
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc', fonts });
	const { spans } = await (await openPdf(bytes)).page(0);
	const left = spans.find(({ text }) => text === 'AAAA');
	const right = spans.find(({ text }) => text === 'BBBB');
	if (!left || !right) throw new Error('Expected both aligned labels');
	const metrics = pdfGridMetrics(workbook, 0, sheet, staticPdfFonts({ fonts }), true);
	const unit = 72 / 2540;
	const printWidth = metrics.printColWidth?.(0);
	if (printWidth === undefined) throw new Error('Expected Calc print metrics');
	const rightEdge = left.x + printWidth * 0.75 - 71 * unit;
	expect(right.x).toBeCloseTo(rightEdge - Math.round((4 * 0.7 * 11) / unit) * unit, 2);
});

it('continues the Calc page numbers across sheets and honors an explicit restart', async () => {
	const workbook = createWorkbook({ sheets: ['First', 'Restarts', 'Continues'] });
	const edit = createEditSession(workbook);
	for (const index of [0, 1, 2]) {
		edit.setCellValue(index, 0, 0, `Contents ${index}`);
		edit.setPageSetup(index, {
			footer: '&CPage &P',
			...(index === 1 ? { firstPageNumber: 5 } : {}),
		});
	}
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const pdf = await openPdf(bytes);
	expect(report.pages).toBe(3);
	for (const [index, number] of [1, 5, 6].entries())
		expect((await pdf.page(index)).spans.map(({ text }) => text).join('')).toContain(
			`Page ${number}`,
		);
});

it('fits General values and keeps authored line breaks without adding a page', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 1161014163);
	edit.setCellValue(0, 0, 1, 'One\nTwo\nThree\nFour');
	workbook.sheets[0]!.rowInfo.delete(0);
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const pdf = await openPdf(bytes);
	const text = (await pdf.page(0)).spans.map((span) => span.text);
	expect(report.pages).toBe(1);
	expect(text).toEqual(expect.arrayContaining(['1.2E+09', 'One', 'Two', 'Three', 'Four']));
});

it('positions glyphs on the print grid after an authored line break', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const normal = workbook.styles[0]!;
	workbook.styles.push({
		...normal,
		font: { name: 'Liberation Sans', size: 11 },
		alignment: { ...normal.alignment, wrapText: true },
	});
	putCell(sheet, 0, 0, { value: 'Line 1', styleId: 1 });
	putCell(sheet, 1, 0, { value: 'Line 1\nLine 2', styleId: 1 });
	const font = readFileSync(
		new URL(
			'../../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
			import.meta.url,
		),
	);
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Liberation Sans', data: font }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.map(({ text }) => text)).toEqual(['Line 1', 'Line 1', 'Line 2']);
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const contents = new TextDecoder().decode(await document.streamBytes(stream));
	const sequences = contents.match(/\[[^\]]+\] TJ/gu);
	expect(sequences, contents).toHaveLength(3);
	expect(sequences?.[0]).toMatch(/^\[<[^>]+>\] TJ$/u);
	expect(sequences?.[1]).toMatch(/>\s*-?\d+\s*</u);
});

it('truncates wrapped Calc glyph advances at the actual printer font height', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setColumnWidth(0, [0], 6);
	edit.setPageSetup(0, { scale: 97 });
	workbook.styles.push({
		...workbook.styles[0]!,
		font: { name: 'Test Face', size: 11 },
		alignment: { wrapText: true },
	});
	putCell(workbook.sheets[0]!, 0, 0, { value: 'ABA ABA ABA', styleId: 1 });
	const { bytes } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Test Face', data: syntheticTrueType() }],
	});
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.map(({ text }) => text)).toEqual(['ABA', 'ABA', 'ABA']);
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const contents = new TextDecoder().decode(await document.streamBytes(stream));
	expect(contents.match(/\[<0001> 1 <0002> 1 <0001>\] TJ/gu), contents).toHaveLength(3);
});

it('prints Calc multiline cells after the ordinary cell text for the page', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'First line\nSecond line');
	edit.setCellValue(0, 0, 1, 'Row one');
	edit.setCellValue(0, 1, 0, 'Row two');
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual([
		'Row one',
		'Row two',
		'First line',
		'Second line',
	]);
});

it('fits number-format fill to the printed cell width', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles.push({ ...workbook.styles[0]!, numFmt: '"$"*x0.00' });
	sheet.columns.push({ min: 0, max: 0, width: 16 });
	putCell(sheet, 0, 0, { value: 7.5, styleId: 1 });
	const text = async (printProfile: 'calc' | 'excel') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile });
		return (await (await openPdf(bytes)).page(0)).spans[0]?.text;
	};
	expect(await text('calc')).toMatch(/^\$x{2,}7\.50$/u);
	expect(await text('excel')).toMatch(/^\$x{2,}7\.50$/u);
});

it('keeps numeric logical results in occupied fixed-height Calc rows', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	sheet.rowInfo.set(0, { height: 16, customHeight: true });
	for (const row of [0, 1]) {
		putCell(sheet, row, 0, { value: false, formula: 'FALSE()' });
		putCell(sheet, row, 1, { value: true, formula: 'TRUE()' });
	}
	const text = async (printProfile: 'calc' | 'excel') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile });
		return (await (await openPdf(bytes)).page(0)).spans.map(({ text }) => text);
	};
	expect(await text('calc')).toEqual(['0', 'TRUE', 'FALSE', 'TRUE']);
	expect(await text('excel')).toEqual(['FALSE', 'TRUE', 'FALSE', 'TRUE']);
});

it('prints early serial dates against the Calc calendar', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles.push({ ...workbook.styles[0]!, numFmt: 'yyyy-mm-dd' });
	putCell(sheet, 0, 0, { value: 1, styleId: 1 });
	sheet.columns.push({ min: 0, max: 0, width: 20 });
	const text = async (printProfile: 'calc' | 'excel') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile });
		return (await (await openPdf(bytes)).page(0)).spans.map((span) => span.text);
	};
	expect(await text('calc')).toEqual(['1899-12-31']);
	expect(await text('excel')).toEqual(['1900-01-01']);
});

it('prints the band and inside grid from an authored table style', async () => {
	const workbook = createWorkbook();
	const styles = parseStyles(
		`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<dxfs count="2">
			<dxf><border><vertical style="thin"><color rgb="FF0000FF"/></vertical></border></dxf>
			<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></dxf>
		</dxfs>
		<tableStyles count="1"><tableStyle name="Proof" table="1" count="2">
			<tableStyleElement type="wholeTable" dxfId="0"/>
			<tableStyleElement type="firstRowStripe" dxfId="1"/>
		</tableStyle></tableStyles>
	</styleSheet>`,
		[],
	);
	if (!styles.customTableStyles) throw new Error('Expected a parsed table style');
	workbook.customTableStyles = styles.customTableStyles;
	const sheet = workbook.sheets[0]!;
	sheet.tables.push({
		id: 1,
		name: 'Table1',
		displayName: 'Table1',
		headerRow: true,
		totalsRow: false,
		columns: [{ name: 'Name' }, { name: 'Count' }],
		range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
		styleName: 'Proof',
		showRowStripes: true,
	});
	createEditSession(workbook).setRangeValues(0, { row: 0, col: 0 }, [
		['Name', 'Count'],
		['A', 2],
	]);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(content).toContain('1 0 0 rg');
	expect(content).toContain('0 0 1 RG');
});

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

it('uses the Calc reference width for explicit Arial columns and pads the implicit width', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles[0]!.font = { name: 'Arial', size: 10 };
	sheet.columns.push({ min: 0, max: 0, width: 20 });
	const metrics = pdfGridMetrics(workbook, 0, sheet, staticPdfFonts({}), true);
	expect(metrics.colWidth(0) * 0.75).toBeCloseTo(111);
	expect(metrics.colWidth(1) * 0.75).toBeCloseTo(48.15);
});

it('wraps Calc cell text within the print insets', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles[0]!.font = { name: 'Arial', size: 10 };
	workbook.styles.push({ ...workbook.styles[0]!, alignment: { wrapText: true } });
	sheet.columns.push({ min: 0, max: 0, width: 9.14 });
	sheet.rowInfo.set(0, { height: 46.25, customHeight: true });
	putCell(sheet, 0, 0, { value: 'Should not affect other sheets', styleId: 1 });
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(['Should not', 'affect', 'other', 'sheets']);
});

it('keeps the earlier run font after flattening a paragraph break in Calc', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	sheet.columns.push({ min: 0, max: 0, width: 30 });
	putCell(sheet, 0, 0, {
		value: 'First\nSecond',
		richText: [
			{ text: 'First\n', font: { bold: true } },
			{ text: 'Second', font: { bold: false } },
		],
	});
	putCell(sheet, 1, 0, {
		value: 'Bold Plain',
		richText: [
			{ text: 'Bold ', font: { bold: true } },
			{ text: 'Plain', font: { bold: false } },
		],
	});
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text, font }) => [text.trim(), font.bold])).toEqual([
		['FirstSecond', true],
		['Bold', true],
		['Plain', false],
	]);
});

it('uses the priority of a standalone x14 conditional formula in Calc PDFs', async () => {
	const workbook = createWorkbook({ sheets: ['Report', 'Criterion'] });
	const [report, criterion] = workbook.sheets;
	putCell(report!, 0, 0, { value: 'Match' });
	putCell(criterion!, 0, 0, { value: 'Match' });
	report!.conditionalFormats.push({
		ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
		rules: [
			{
				type: 'containsText',
				text: 'Match',
				priority: 2,
				style: {
					fill: { type: 'pattern', pattern: 'solid', bgColor: { rgb: 'FF0000' } },
				},
			},
		],
	});
	report!.preserved.set('extLst', [
		`<extLst xmlns="${NS.x}" xmlns:x14="${NS.x14}" xmlns:xm="${NS.xm}">
			<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>
				<x14:conditionalFormatting><x14:cfRule type="cellIs" operator="equal" priority="1">
					<xm:f>Criterion!$A$1</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF00B050"/></patternFill></fill></x14:dxf>
				</x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting>
			</x14:conditionalFormattings></ext>
		</extLst>`,
	]);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc', sheets: [0] });
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(content).toContain('0 0.690196 0.313725 rg');
});

it('uses the Calc system colour for themed worksheet text', async () => {
	const workbook = createWorkbook();
	workbook.theme = parseTheme(
		`<a:theme xmlns:a="${NS.a}"><a:themeElements><a:clrScheme name="System">
			<a:dk1><a:sysClr val="windowText" lastClr="00FF00"/></a:dk1>
		</a:clrScheme></a:themeElements></a:theme>`,
	);
	workbook.styles[0]!.font = { name: 'Arial', color: { theme: 1 } };
	putCell(workbook.sheets[0]!, 0, 0, { value: 'System colour' });
	const color = async (printProfile: 'excel' | 'calc') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile });
		return (await (await openPdf(bytes)).page(0)).spans[0]?.color;
	};
	expect(await color('calc')).toBe('#000000');
	expect(await color('excel')).toBe('#00ff00');
});

it('prints referenced array formulas in Calc syntax without changing the workbook', async () => {
	const workbook = createWorkbook({ sheets: ['Caption', 'Source Data'] });
	const [caption, source] = workbook.sheets;
	putCell(source!, 0, 0, {
		value: 42,
		formula: 'IF(TRUE, SUM(B1#), COUNT({TRUE;FALSE}))',
		arrayRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
	});
	const value = '=IF(TRUE, SUM(B1#), COUNT({TRUE;FALSE}))';
	putCell(caption!, 0, 0, { value, formula: "FORMULATEXT('Source Data'!A1)" });
	caption!.columns.push({ min: 0, max: 0, width: 90 });
	const text = async (printProfile: 'calc' | 'excel') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile, sheets: [0] });
		return (await (await openPdf(bytes)).page(0)).spans.map((span) => span.text);
	};
	expect(await text('calc')).toEqual([
		'{=IF(TRUE(), SUM(_xlfn.anchorarray(B1)), COUNT({TRUE;FALSE}))}',
	]);
	expect(await text('excel')).toEqual([value]);
	expect(caption!.rows.get(0)?.get(0)?.value).toBe(value);
});

it('propagates Calc array import errors only in the Calc PDF', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, {
		value: 42,
		formula: 'F1#',
		arrayRange: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
	});
	putCell(sheet, 1, 0, { value: 43 });
	putCell(sheet, 0, 1, { value: 43, formula: 'A2' });
	putCell(sheet, 0, 2, { value: true, formula: 'ISREF(F1#)' });
	putCell(sheet, 1, 2, { value: true, formula: 'C1=TRUE' });
	const text = async (printProfile: 'calc' | 'excel') => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile });
		return (await (await openPdf(bytes)).page(0)).spans.map((span) => span.text);
	};
	expect(await text('calc')).toEqual(['#NAME?', '#NAME?', 'Err:509', '#NAME?', 'Err:509']);
	expect(await text('excel')).toEqual(['42', '43', 'TRUE', '43', 'TRUE']);
	expect(sheet.rows.get(0)?.get(0)).toMatchObject({ value: 42, formula: 'F1#' });
});

it('prints imported matrix results using Calc value and reference rules', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const arrayRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } };
	putCell(sheet, 0, 0, { value: 'TRUE!', formula: '{TRUE;FALSE}&"!"', arrayRange });
	putCell(sheet, 1, 0, { value: 'FALSE!' });
	putCell(sheet, 0, 1, { value: true, formula: '2>1', dynamicArray: true });
	putCell(sheet, 0, 2, { value: false, formula: 'ISFORMULA(B2)' });
	const follower = { value: false, spillAnchor: { row: 0, col: 1 } };
	putCell(sheet, 1, 1, follower);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const text = (await (await openPdf(bytes)).page(0)).spans.map((span) => span.text);
	expect(text).toEqual(['1!', '1', 'TRUE', '0!', '0']);
	expect(follower.value).toBe(false);
});

it('uses the imported formula cache at the inferred Calc print edge of a data table', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, { value: 2 });
	putCell(sheet, 0, 1, { formula: 'A1*3', value: 6 });
	putCell(sheet, 1, 1, { value: 10 });
	putCell(sheet, 1, 2, { value: 20 });
	putCell(sheet, 2, 0, { formula: 'B1', value: 6 });
	putCell(sheet, 2, 1, { value: 30 });
	putCell(sheet, 2, 2, { value: 60 });
	sheet.dataTables = [
		{ dtr: true, r1: 'A1', ref: { start: { row: 2, col: 1 }, end: { row: 2, col: 2 } } },
	];
	const printed = async () => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		return (await (await openPdf(bytes)).page(0)).spans.map(({ text }) => text);
	};
	expect((await printed()).slice(-3)).toEqual(['6', '30', '6']);
	expect(sheet.rows.get(2)?.get(2)?.value).toBe(60);
	putCell(sheet, 3, 3, { value: 'Beyond the table' });
	expect((await printed()).slice(-4)).toEqual(['6', '30', '60', 'Beyond the table']);
});

it('keeps a merged title centered across a Calc print column break', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles.push({ ...workbook.styles[0]!, alignment: { horizontal: 'center' } });
	putCell(sheet, 0, 0, { value: 'Whole title', styleId: 1 });
	putCell(sheet, 1, 0, { value: 'First slice' });
	putCell(sheet, 1, 2, { value: 'Second slice' });
	sheet.columns.push({ min: 0, max: 2, width: 16 });
	sheet.merges.push({ start: { row: 0, col: 0 }, end: { row: 0, col: 2 } });
	createEditSession(workbook).setPageBreak(0, 'col', 1);
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const pdf = await openPdf(bytes);
	expect(report.pages).toBe(2);
	expect((await pdf.page(0)).spans.map((span) => span.text)).toEqual(['First slice']);
	expect((await pdf.page(1)).spans.map((span) => span.text)).toEqual([
		'Whole title',
		'Second slice',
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
	expect((await pdf.page(0)).spans.map(({ text }) => text).join('')).toBe('VisiblePage 1 of 1');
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

it('prints a shaded DrawingML outline with Calc color and stroke precision', async () => {
	const workbook = createWorkbook();
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'shape',
		anchor: {
			from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
			ext: { cx: 500000, cy: 400000 },
		},
		shape: {
			kind: 'shape',
			frame: { x: 0, y: 0, width: 500000, height: 400000 },
			geometry: 'rect',
			line: {
				widthEmu: 12700,
				fill: {
					kind: 'solid',
					color: { kind: 'srgb', value: '4472C4', transforms: [{ name: 'shade', value: '50000' }] },
				},
			},
		},
	});
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const doc = await PdfDocument.open(bytes);
	const stream = await doc.resolve(doc.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the drawing on the printed page');
	const content = new TextDecoder().decode(await doc.streamBytes(stream));
	expect(content).toMatch(/0\.196078 0\.329412 0\.564706 RG\n1\.322835 w/u);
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

it('positions each embedded glyph of rotated Calc shape text on the printer grid', async () => {
	const workbook = createWorkbook();
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'Rotated text box',
		anchor: {
			from: { row: 3, col: 2, rowOffset: 0, colOffset: 0 },
			ext: { cx: 1524000, cy: 762000 },
		},
		shape: {
			kind: 'shape',
			geometry: 'rect',
			frame: { x: 0, y: 0, width: 1524000, height: 762000 },
			rotation: 44,
			text: {
				paragraphs: [{ runs: [{ text: 'AB', typeface: 'Fixture', sizePt: 11 }] }],
				text: 'AB',
			},
		},
	});
	const { bytes, report } = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [{ family: 'Fixture', data: syntheticTrueType() }],
	});
	expect(report.pages).toBe(1);
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.map(({ text }) => text)).toEqual(['A', 'B']);
	const [first, second] = spans;
	if (!first || !second) throw new Error('Expected both shape glyphs');
	const unit = 72 / 2540;
	expect(second.x - first.x).toBeCloseTo(167 * unit, 4);
	expect(second.y - first.y).toBeCloseTo(161 * unit, 4);
});

it('matches the three Calc pages for the Excel chart families fixture', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-chart-families.xlsx', import.meta.url));
	const workbook = await loadXlsx(bytes);
	const calc = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const excel = await exportXlsxPdf(workbook, { printProfile: 'excel' });
	expect(calc.report.pages).toBe(3);
	const bubbles = async (bytes: Uint8Array) => {
		const page = await (await openPdf(bytes)).page(0);
		return (page.paths ?? []).filter(
			(path) =>
				path.fill === '#156082' &&
				path.y0 > 500 &&
				path.y1 < 690 &&
				path.segments.some(({ op }) => op === 'C'),
		);
	};
	const calcBubbles = await bubbles(calc.bytes);
	const excelBubbles = await bubbles(excel.bytes);
	expect(calcBubbles).toHaveLength(4);
	expect(excelBubbles).toHaveLength(4);
	const diameter = (paths: Awaited<ReturnType<typeof bubbles>>) =>
		Math.max(...paths.map(({ x0, x1 }) => x1 - x0));
	expect(diameter(calcBubbles)).toBeGreaterThan(diameter(excelBubbles) * 1.3);
	const minOpacity = (paths: Awaited<ReturnType<typeof bubbles>>) =>
		Math.min(...paths.map(({ fillAlpha }) => fillAlpha ?? 1));
	expect(minOpacity(calcBubbles)).toBeGreaterThan(minOpacity(excelBubbles));
	const calcPdf = await openPdf(calc.bytes);
	const firstPage = await calcPdf.page(0);
	expect(firstPage.spans.map(({ text }) => text)).toContain('-60');
	const document = await PdfDocument.open(calc.bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const contents = new TextDecoder().decode(await document.streamBytes(stream));
	expect(contents).toContain('439.93 288.33 l');
	const laterText = await Promise.all(
		[1, 2].map(async (i) => (await calcPdf.page(i)).spans.map(({ text }) => text).join('\n')),
	);
	expect(laterText[0]).toContain('[3-12.25]');
	expect(laterText[0]).toContain('Close');
	expect(laterText[1]).toContain('Produce sunburst');
	expect(laterText[1]).toContain('of LibreOffice');
	expect(calc.report.omitted.filter(({ kind }) => kind === 'chart')).toHaveLength(3);
	expect(excel.report.omitted.some(({ reason }) => reason.includes('Calc print profile'))).toBe(
		false,
	);
});

it('uses measured Calibri widths for Calc imports and refreshes the saved automatic heights', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const normal = workbook.styles[0]!;
	normal.font = { ...normal.font, name: 'Calibri', size: 11 };
	workbook.styles.push({ ...normal, font: { ...normal.font, size: 14 } });
	putCell(sheet, 0, 0, { value: 'A heading', styleId: 1 });
	sheet.columns.push({ min: 0, max: 0, width: 10 });
	sheet.rowInfo.set(0, { height: 18.75 });
	sheet.rowInfo.set(1, { height: 18.75, customHeight: true });
	const digits = Array.from({ length: 10 }, (_, digit) => [48 + digit, 1] as const);
	const fonts = staticPdfFonts({ fonts: [{ family: 'Calibri', data: syntheticTrueType(digits) }] });
	const metrics = pdfGridMetrics(workbook, 0, sheet, fonts, true);
	expect(metrics.colWidth(0)).toBe(88);
	expect(metrics.rowHeight(0) * 0.75).toBeCloseTo(17.35);
	expect(metrics.rowHeight(1)).toBe(25);
});

it('recomputes a saved Calc print row without rounding a large-font height to a screen pixel', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	workbook.styles.push({ ...workbook.styles[0]!, font: { name: 'Calibri', size: 20 } });
	putCell(sheet, 0, 0, { value: 'Title', styleId: 1 });
	sheet.rowInfo.set(0, { height: 26.25 });
	sheet.rowInfo.set(1, { height: 26.25, customHeight: true });
	const metrics = pdfGridMetrics(workbook, 0, sheet, staticPdfFonts({}), true);
	expect(metrics.rowHeight(0) * 0.75).toBeCloseTo(24.45);
	expect(metrics.rowHeight(1) * 0.75).toBeCloseTo(26.25);
});

it('prints Calc pivot totals and borders using the cached report cells', async () => {
	const bytes = readFileSync(
		new URL('../__fixtures__/excel-pivot-compact-top.xlsx', import.meta.url),
	);
	const workbook = await loadXlsx(bytes);
	const calc = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const excel = await exportXlsxPdf(workbook);
	expect(calc.report.pages).toBe(2);
	const page = await (await openPdf(calc.bytes)).page(0);
	const spans = page.spans.map(({ text }) => text);
	expect(spans).toContain('Total Result');
	expect(spans).toContain('57');
	expect(page.rules.some(({ stroked, lineWidth }) => stroked && lineWidth >= 1.9)).toBe(true);
	expect((await (await openPdf(excel.bytes)).page(0)).spans.map(({ text }) => text)).toContain(
		'Grand Total',
	);
});

it('expands compact cross-tab row labels and retains their cached amounts in the Calc PDF', async () => {
	const bytes = readFileSync(
		new URL('../__fixtures__/excel-pivot-captions-zh-compact.xlsx', import.meta.url),
	);
	const workbook = await loadXlsx(bytes);
	const latin = readFileSync(
		new URL(
			'../../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
			import.meta.url,
		),
	);
	const calc = await exportXlsxPdf(workbook, {
		printProfile: 'calc',
		fonts: [
			{ family: 'Arial Narrow', data: latin },
			{
				family: 'Test CJK',
				data: syntheticTrueType([
					[0x6c42, 1],
					[0x548c, 2],
					[0x9879, 3],
				]),
			},
		],
	});
	expect(calc.report.pages).toBe(2);
	const page = await (await openPdf(calc.bytes)).page(0);
	const labels = page.spans.map(({ text }) => text);
	expect(labels.join('')).toContain('求和项:Amount');
	expect(labels).toEqual(
		expect.arrayContaining(['Category', 'Region', 'Year', 'Fruit Result', 'Total Result', '75.75']),
	);
	expect(page.rules.some(({ stroked, lineWidth }) => stroked && lineWidth >= 1.9)).toBe(true);
});

it('hides the latest time when Calc maps a hidden filter member to a shared date label', () => {
	const dateLabel = (serial: number) => String(Math.floor(serial));
	const hidden = calcHiddenDates([2.7, 3.5, 2.1, 2.9, 2.2, null], [2, 3], dateLabel);
	expect(hidden).toEqual(new Set([pivotValueKey(2.9), pivotValueKey(3.5)]));
	expect(calcHiddenDates([2.1, 2.2, 3.5], [3], dateLabel)).toBeUndefined();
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

it('prints the complete equation fallback using its authored font', async () => {
	const bytes = readFileSync(
		new URL('../__fixtures__/excel-equation-native.xlsx', import.meta.url),
	);
	const workbook = await loadXlsx(bytes);
	const drawing = workbook.sheets[0]?.drawings[0];
	if (drawing?.kind !== 'unsupported' || !drawing.shape)
		throw new Error('Expected an equation shape');
	const svg = shapeSvg(drawing.shape, 140, 22, { calcPrint: true, theme: workbook.theme });
	expect(svg).toContain('font-family="&quot;Cambria Math&quot;');
	expect(svg).not.toContain('<clipPath');
	const { bytes: output, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(report.pages).toBe(1);
	const pdf = await openPdf(output);
	const { spans } = await pdf.page(0);
	expect(spans.map(({ text }) => text)).toEqual(['"Type equation here."']);
	expect(spans[0]?.fontSize).toBeCloseTo(10.998, 3);
	expect(spans[0]?.x).toBeCloseTo(174.614, 3);
});
