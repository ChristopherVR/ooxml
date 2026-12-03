import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { decodeBase64 } from '../../digest';
import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { PRINT_MARGINS } from '../layout/print-layout';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { exportXlsxPdf, listXlsxPdfSheets } from './index';

it('reserves the measured Calc header height above the worksheet rows', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Worksheet body');
	const baseline = async () => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		const { spans } = await (await openPdf(bytes)).page(0);
		return spans.find(({ text }) => text === 'Worksheet body')?.y;
	};
	const withoutHeader = await baseline();
	edit.setPageSetup(0, { header: '&C&18Worksheet header' });
	const withHeader = await baseline();
	expect(
		withoutHeader !== undefined && withHeader !== undefined && withHeader - withoutHeader,
	).toBeCloseTo(2.1, 1);
});

it('reserves the Calc header line for a picture on the first page', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Worksheet body');
	const bodyBaseline = async (firstHeader: string) => {
		edit.setPageSetup(0, {
			differentFirst: true,
			firstHeader,
			margins: { ...PRINT_MARGINS, header: 0.3 },
		});
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		const { spans } = await (await openPdf(bytes)).page(0);
		return spans.find(({ text }) => text === 'Worksheet body')?.y;
	};
	const withoutHeader = await bodyBaseline('');
	const textHeader = await bodyBaseline('&RTitle');
	const pictureHeader = await bodyBaseline('&R&G');
	expect(pictureHeader).toBe(textHeader);
	expect(pictureHeader).toBeGreaterThan(withoutHeader!);
});

it('clips Calc header and footer ink to the print margins', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'Body');
	edit.setPageSetup(0, {
		header: '&CHeader',
		footer: '&RFooter',
		margins: { ...PRINT_MARGINS, left: 1, right: 1 },
	});
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const pdf = await PdfDocument.open(bytes);
	const stream = await pdf.resolve(pdf.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const contents = new TextDecoder().decode(await pdf.streamBytes(stream));
	expect(contents).toMatch(/q\n96 0 624 1056 re\nW n\n[\s\S]*?ET\n[\s\S]*?ET\nQ/u);
});

it('prints a Calc sheet with a sparkline and no stored cell values', async () => {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	edit.setRangeValues(0, { row: 0, col: 0 }, [[2, -1, 3]]);
	edit.createSparklineGroup(1, 'Data!A1:C1', parseRange('F1')!, {
		type: 'column',
		negative: true,
		colorSeries: { rgb: '376092' },
		colorNegative: { rgb: 'D00000' },
	});
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc', sheets: [1] });
	expect(report.pages).toBe(1);
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	const bars = page.rules.filter(({ kind, filled, x0 }) => kind === 'rect' && filled && x0 > 250);
	expect(bars.map(({ color }) => color)).toEqual(['#376092', '#d00000', '#376092']);
});

it('prints a vector gradient for Calc data bars', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-features.xlsx', import.meta.url));
	const result = await exportXlsxPdf(await loadXlsx(bytes), { printProfile: 'calc' });
	const document = await PdfDocument.open(result.bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	const bars = [...content.matchAll(/W n\n((?:[\d. ]+ rg\n[\d. lm]+ h f\*\n)+)Q/gu)];
	expect(bars).toHaveLength(5);
	for (const [, bands] of bars) {
		expect(bands).toMatch(/^0\.(388235|392157) 0\.556863 0\.776471 rg\n/u);
		expect(bands).toMatch(/\n1 1 1 rg\n[^\n]+ h f\*\n$/u);
		expect(bands?.match(/ h f\*/gu)?.length).toBeGreaterThan(100);
	}
});

it('renders conditional traffic light icons and keeps their cell values in Calc PDFs', async () => {
	const workbook = await loadXlsx(
		readFileSync(new URL('../__fixtures__/excel-features.xlsx', import.meta.url)),
	);
	const { bytes, report } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	const fills = page.paths?.map(({ fill }) => fill);
	expect(fills?.filter((fill) => fill === '#ed3d3b')).toHaveLength(2);
	expect(fills?.filter((fill) => fill === '#ed8733')).toHaveLength(2);
	expect(fills?.filter((fill) => fill === '#309048')).toHaveLength(1);
	expect(page.spans.map(({ text }) => text)).toEqual(expect.arrayContaining(['3.75', '93.75']));
	expect(report.omitted.map(({ kind }) => kind)).not.toContain('cell decoration');
});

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

it('keeps row breaks with fit-to-width and automatic height after a workbook round trip', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellInput(0, 0, 0, 'Column heading');
	edit.setCellInput(0, 1, 0, 'First data');
	edit.setCellInput(0, 2, 0, 'Second data');
	edit.setPageSetup(0, {
		printArea: parseRange('A1:B3')!,
		fitToWidth: 1,
		fitToHeight: 0,
		header: '&LPage &P of &N',
	});
	edit.setPrintTitles(0, { rows: { start: 0, end: 0 } });
	edit.setPageBreak(0, 'row', 2);
	const { bytes, report } = await exportXlsxPdf(await loadXlsx(await saveXlsx(workbook)));
	const pdf = await openPdf(bytes);
	expect(report.pages).toBe(2);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual([
		'Page 1 of 2',
		'Column heading',
		'First data',
	]);
	expect((await pdf.page(1)).spans.map(({ text }) => text)).toEqual([
		'Page 2 of 2',
		'Column heading',
		'Second data',
	]);
});

it('clips spilled text at the next occupied cell, beyond its own column', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellInput(0, 0, 0, 'This text is long enough to cross the next cell and get clipped');
	edit.setCellInput(0, 0, 2, 'Occupied');
	const { bytes } = await exportXlsxPdf(workbook);
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	// The visible clip starts in A1 and spans A1:B1. C1 stops the overflow.
	const clips = [...content.matchAll(/^([0-9.]+) 0 ([0-9.]+) [0-9.]+ re\nW n$/gmu)];
	expect(clips).toHaveLength(2);
	expect(clips[0]?.[1]).toBe('0');
	expect(clips[0]?.[2]).toBe(clips[1]?.[1]);
	expect(Number(clips[0]?.[2])).toBeCloseTo(Number(clips[1]?.[2]) * 2);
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

it('breaks before the tenth column at Excel’s default Calibri print width', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 0, 0, 'First column');
	edit.setCellValue(0, 0, 9, 'Tenth column');
	const { bytes, report } = await exportXlsxPdf(workbook);
	expect(report.pages).toBe(2);
	const pdf = await openPdf(bytes);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual(['First column']);
	expect((await pdf.page(1)).spans.map(({ text }) => text)).toEqual(['Tenth column']);
});

it('matches Excel’s eight printable pages for the chart families fixture', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-chart-families.xlsx', import.meta.url));
	const { report } = await exportXlsxPdf(await loadXlsx(bytes));
	expect(report.pages).toBe(8);
});

it('uses the default paper and zoom for a source page setup with zero values', async () => {
	const workbook = createWorkbook({ sheets: ['Report', 'Empty'] });
	createEditSession(workbook).setCellValue(0, 0, 0, 'Printable report');
	const zip = await JSZip.loadAsync(await saveXlsx(workbook));
	const part = 'xl/worksheets/sheet2.xml';
	const xml = await zip.file(part)!.async('string');
	zip.file(part, xml.replace('</worksheet>', '<pageSetup paperSize="0" scale="0"/></worksheet>'));
	const loaded = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportXlsxPdf(loaded);
	expect(report.sheets.map((sheet) => sheet.pages)).toEqual([1, 0]);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(['Printable report']);
	const saved = await JSZip.loadAsync(await saveXlsx(loaded));
	expect(await saved.file(part)!.async('string')).toMatch(
		/<pageSetup[^>]+paperSize="0"[^>]+scale="0"/u,
	);
});

it('does not print a hidden shape or use its anchor to extend pagination', async () => {
	const workbook = createWorkbook();
	createEditSession(workbook).setCellValue(0, 0, 0, 'Visible cell');
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'shape',
		anchor: {
			from: { row: 0, col: 30, colOffset: 0, rowOffset: 0 },
			ext: { cx: 952500, cy: 952500 },
		},
		shape: {
			kind: 'shape',
			name: 'Hidden rectangle',
			hidden: true,
			geometry: 'rect',
			frame: { x: 0, y: 0, width: 952500, height: 952500 },
		},
	});
	const { bytes, report } = await exportXlsxPdf(workbook);
	expect(report.pages).toBe(1);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(['Visible cell']);
});

it('uses a rotated shape’s printed bounds to decide whether it needs another page', async () => {
	const workbook = createWorkbook();
	workbook.sheets[0]!.drawings.push({
		kind: 'unsupported',
		description: 'shape',
		anchor: {
			from: { row: 2, col: 7, colOffset: 0, rowOffset: 0 },
			ext: { cx: 285750, cy: 4953000 },
		},
		shape: {
			kind: 'shape',
			geometry: 'rect',
			rotation: 90,
			frame: { x: 0, y: 0, width: 4953000, height: 285750 },
		},
	});
	expect((await exportXlsxPdf(workbook)).report.pages).toBe(1);
});

it('prints the authored SmartArt and keeps its node labels selectable', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-smartart.xlsx', import.meta.url));
	const result = await exportXlsxPdf(await loadXlsx(bytes));
	expect(result.report.pages).toBe(1);
	expect(result.report.omitted).toEqual([]);
	const pdf = await openPdf(result.bytes);
	expect((await pdf.page(0)).spans.map(({ text }) => text)).toEqual([
		'SmartArt below',
		'Plan',
		'Build',
		'Ship',
	]);
});

it('fits the cached SmartArt labels with the artwork on a Calc print page', async () => {
	const bytes = readFileSync(new URL('../__fixtures__/excel-smartart.xlsx', import.meta.url));
	const workbook = await loadXlsx(bytes);
	const result = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	expect(result.report.pages).toBe(1);
	const pdf = await openPdf(result.bytes);
	const { spans } = await pdf.page(0);
	const plan = spans.find(({ text }) => text === 'Plan');
	const ship = spans.find(({ text }) => text === 'Ship');
	if (!plan || !ship) throw new Error('Expected the SmartArt labels on the exported page');
	expect(plan.fontSize).toBeCloseTo(57.6, 3);
	expect(ship.y - plan.y).toBeCloseTo(115.65, 1);

	const drawing = workbook.sheets[0]?.drawings.find((object) => object.kind === 'smartArt');
	const paragraph = drawing?.diagram?.shapes[0]?.text?.paragraphs[0];
	if (!paragraph) throw new Error('Expected the cached Plan paragraph');
	paragraph.spaceAfter = { unit: 'percent', value: 0 };
	const trimmed = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const trimmedPage = await (await openPdf(trimmed.bytes)).page(0);
	const trimmedPlan = trimmedPage.spans.find(({ text }) => text === 'Plan');
	if (!trimmedPlan) throw new Error('Expected the Plan label after editing paragraph spacing');
	expect(trimmedPlan.y - plan.y).toBeCloseTo(10.09, 1);
});

it('prints each authored border segment along the perimeter of a merged cell', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const merge = parseRange('A1:B2')!;
	edit.setCellValue(0, 0, 0, 'Merged');
	edit.setBorders(0, parseRange('B1')!, 'right', { style: 'thin', color: { rgb: 'FF0000' } });
	edit.setBorders(0, parseRange('B2')!, 'right', { style: 'thin', color: { rgb: '0000FF' } });
	workbook.sheets[0]!.merges.push(merge);
	const { bytes } = await exportXlsxPdf(workbook);
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected an exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	const red = /1 0 0 RG\n[^\n]+\n([0-9.]+) 0 m \1 ([0-9.]+) l S/u.exec(content);
	const blue = /0 0 1 RG\n[^\n]+\n([0-9.]+) ([0-9.]+) m \1 ([0-9.]+) l S/u.exec(content);
	expect(red?.slice(1)).toEqual(blue?.slice(1, 3));
	expect(Number(blue?.[3])).toBeGreaterThan(Number(red?.[2]));
});

it('fits wrapped text in an automatic row without resizing an authored row', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const text = 'One\nTwo\nThree\nFour\nFive';
	edit.setCellValue(0, 0, 0, text);
	edit.setCellValue(0, 1, 0, 'Fixed\nWidth\nOwned\nHeight\nClipped');
	edit.applyStyle(0, [parseRange('A1:A2')!], { alignment: { wrapText: true } });
	edit.setRowHeight(0, [1], 15);
	workbook.sheets[0]!.rowInfo.delete(0);
	const { bytes } = await exportXlsxPdf(workbook);
	const pdf = await openPdf(bytes);
	const spans = (await pdf.page(0)).spans.map(({ text }) => text);
	expect(spans.slice(0, 5)).toEqual(text.split('\n'));
	expect(spans).not.toContain('Clipped');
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

it('keeps drawing ink past the last used Calc row', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const anchor = pictureAnchorAt({ row: 0, col: 0 }, 120, 60);
	edit.addShape(0, anchor, { kind: 'preset', preset: 'rightArrow', name: 'Arrow' });
	const bottom = async () => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		const page = await (await openPdf(bytes)).page(0);
		return page.paths?.find(({ fill }) => fill !== undefined)?.y1;
	};
	expect(await bottom()).toBeCloseTo(99.014, 3);
	edit.setPageSetup(0, { printArea: parseRange('A1:C1')! });
	expect(await bottom()).toBeLessThan(70);
});

it('keeps the authored picture size for a Calc two-cell anchor that only moves', async () => {
	const data = readFileSync(new URL('../__fixtures__/excel-features.xlsx', import.meta.url));
	const workbook = await loadXlsx(data);
	const reopened = await loadXlsx(await saveXlsx(workbook));
	for (const source of [workbook, reopened]) {
		const { bytes } = await exportXlsxPdf(source, { printProfile: 'calc' });
		const { images } = await (await openPdf(bytes)).page(1, { images: true });
		expect(images).toHaveLength(1);
		expect(images[0]?.width).toBeCloseTo(39.969, 2);
		expect(images[0]?.height).toBeCloseTo(39.969, 2);
	}
});

it('uses the embedded PNG resolution for Calc picture cropping', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	// A 7 by 5 pixel PNG declaring 220 dpi in its pHYs chunk.
	const png = decodeBase64(
		'iVBORw0KGgoAAAANSUhEUgAAAAcAAAAFCAIAAAAG+GGPAAAACXBIWXMAACHVAAAh1QEEnLSdAAAAE0lEQVR4nGNk+M+ACZiwiFFDFABuKAEJTd4W3gAAAABJRU5ErkJggg==',
	)!;
	edit.addImage(0, png, 'image/png', pictureAnchorAt({ row: 0, col: 0 }, 80, 40));
	const drawing = workbook.sheets[0]?.drawings[0];
	if (drawing?.kind !== 'image') throw new Error('Missing test image');
	drawing.crop = { cropLeft: 0.21, cropRight: 0.3, cropTop: 0, cropBottom: 0 };

	const reopened = await loadXlsx(await saveXlsx(workbook));
	for (const printProfile of ['calc', 'excel'] as const) {
		const { bytes } = await exportXlsxPdf(reopened, { printProfile });
		const { images } = await (await openPdf(bytes)).page(0, { images: true });
		expect(images).toHaveLength(1);
		// The 81-unit image has 17 units cropped at left and 24 at right.
		const fullWidth = printProfile === 'calc' ? (2116 * 72 * 81) / (2540 * 40) : 60 / 0.49;
		expect(images[0]?.width).toBeCloseTo(fullWidth, 3);
	}
});

it('paints rotated worksheet SVG pictures and keeps their raster fallback available', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const png = encodePng(1, 1, Uint8Array.of(0, 255, 0));
	const anchor = {
		from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 },
		ext: { cx: 762000, cy: 762000 },
	};
	const svg = (body: string) =>
		new TextEncoder().encode(
			`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 80 80">${body}</svg>`,
		);
	edit.addImage(
		0,
		png,
		'image/png',
		anchor,
		'Vector',
		svg('<path d="M 0 0 L 20 0 L 0 20 Z" fill="#ff0000"/>'),
	);
	edit.rotateDrawing(0, 0, 180);
	edit.addImage(
		0,
		png,
		'image/png',
		{ ...anchor, from: { ...anchor.from, col: 3 } },
		'Fallback',
		svg('<foreignObject width="80" height="80"/>'),
	);
	const reopened = await loadXlsx(await saveXlsx(workbook));
	const { bytes, report } = await exportXlsxPdf(reopened, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	const triangle = page.paths?.find(({ fill }) => fill === '#ff0000');
	expect(triangle?.x0).toBeCloseTo(95.4, 1);
	expect(triangle?.y0).toBeCloseTo(99, 1);
	expect(page.images).toHaveLength(1);
	expect(report.omitted).toEqual([]);
});

it('prints a worksheet with only form controls and respects Print Object', async () => {
	const workbook = createWorkbook();
	const anchor = {
		from: { row: 1, col: 0, colOffset: 0, rowOffset: 0 },
		ext: { cx: 1524000, cy: 285750 },
	};
	workbook.sheets[0]!.drawings.push(
		{
			kind: 'formControl',
			controlType: 'checkbox',
			shapeId: 1,
			anchor,
			caption: 'Include tax',
			sourceXml: '',
		},
		{
			kind: 'formControl',
			controlType: 'button',
			shapeId: 2,
			anchor: { ...anchor, from: { ...anchor.from, col: 30 } },
			caption: 'Screen only',
			printObject: false,
			sourceXml: '',
		},
	);
	const { bytes, report } = await exportXlsxPdf(workbook);
	expect(report.pages).toBe(1);
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(['Include tax']);
});

it('uses the legacy form control position in a Calc PDF', async () => {
	const workbook = createWorkbook();
	const marker = { row: 1, col: 0, colOffset: 0, rowOffset: 0 };
	workbook.sheets[0]!.drawings.push({
		kind: 'formControl',
		controlType: 'checkbox',
		shapeId: 1,
		anchor: { from: marker, to: { ...marker, col: 2, row: 3 } },
		legacyAnchor: {
			from: { ...marker, colOffset: 254000 },
			to: { ...marker, col: 2, row: 3, colOffset: 254000 },
		},
		caption: 'Include tax',
		sourceXml: '',
	});
	const caption = async (calcDisplayDpi = 96) => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc', calcDisplayDpi });
		const page = await (await openPdf(bytes)).page(0);
		return page.spans.find(({ text }) => text === 'Include tax')?.x;
	};
	const legacyPosition = await caption();
	const higherDpiPosition = await caption(144);
	const control = workbook.sheets[0]!.drawings[0]!;
	if (control.kind === 'formControl') delete control.legacyAnchor;
	const defaultPosition = await caption();
	const defaultHigherDpiPosition = await caption(144);
	expect(legacyPosition! - defaultPosition!).toBeCloseTo(20, 3);
	expect(higherDpiPosition! - defaultHigherDpiPosition!).toBeCloseTo(40 / 3, 3);
});

it('prints the Calc scroll track and moves its thumb with the linked cell', async () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const from = { row: 1, col: 0, colOffset: 0, rowOffset: 0 };
	sheet.drawings.push({
		kind: 'formControl',
		controlType: 'scroll',
		shapeId: 1,
		anchor: { from, to: { ...from, row: 2, col: 3 } },
		horizontal: true,
		linkedCell: '$A$1',
		min: 0,
		max: 100,
		page: 10,
		sourceXml: '',
	});
	const edits = createEditSession(workbook);
	const range = async (value: number) => {
		edits.setCellValue(0, 0, 0, value);
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
		const document = await PdfDocument.open(bytes);
		const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
		if (!(stream instanceof PdfStream)) throw new Error('Expected painted form control');
		const content = new TextDecoder().decode(await document.streamBytes(stream));
		const tracks = [
			...content.matchAll(/0\.047059 0\.047059 0\.047059 rg\n(\d+) 0 m\n(\d+) 0 l/gu),
		];
		const face = /0\.92549 0\.913725 0\.847059 rg\n(\d+) 2 m\n(\d+) 2 l/u.exec(content);
		if (tracks.length !== 2 || !face)
			throw new Error('Expected two dark track sections and a thumb');
		expect(Number(tracks[0]?.[2])).toBeLessThan(Number(face[1]));
		expect(Number(tracks[1]?.[1])).toBeGreaterThan(Number(face[2]));
		return {
			start: Number(face[1]),
			width: Number(face[2]) - Number(face[1]),
			end: Number(tracks[1]?.[2]),
		};
	};
	const first = await range(10);
	const last = await range(90);
	expect(last.start).toBeGreaterThan(first.start);
	expect(last.width).toBe(first.width);
	expect(last.start + last.width).toBeLessThan(last.end);
});

it('prints a Calc group box with a break in its frame for the caption', async () => {
	const workbook = await loadXlsx(
		readFileSync(new URL('../__fixtures__/excel-shapes.xlsx', import.meta.url)),
	);
	const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc' });
	const page = await (await openPdf(bytes)).page(0);
	const caption = page.spans.find(({ text }) => text === 'Group');
	const top = page.rules.filter(
		({ kind, color, x0, y0 }) =>
			kind === 'line' && color === '#808080' && x0 > 424 && y0 > 280 && y0 < 286,
	);
	expect(caption?.x).toBeCloseTo(425.6, 1);
	expect(caption?.y).toBeCloseTo(286.5, 1);
	expect(top.filter(({ y0, y1 }) => y0 === y1)).toHaveLength(2);
});

it('uses the Calc display DPI for implicit column padding', async () => {
	const workbook = createWorkbook();
	createEditSession(workbook).setCellValue(0, 0, 1, 'Second column');
	const position = async (calcDisplayDpi: number) => {
		const { bytes } = await exportXlsxPdf(workbook, { printProfile: 'calc', calcDisplayDpi });
		const page = await (await openPdf(bytes)).page(0);
		return page.spans.find(({ text }) => text === 'Second column')?.x;
	};
	expect((await position(96))! - (await position(144))!).toBeCloseTo(1.25, 2);
});

it('reports a group holding a picture as not drawn in PDF export', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	const png = decodeBase64(
		'iVBORw0KGgoAAAANSUhEUgAAAAcAAAAFCAIAAAAG+GGPAAAACXBIWXMAACHVAAAh1QEEnLSdAAAAE0lEQVR4nGNk+M+ACZiwiFFDFABuKAEJTd4W3gAAAABJRU5ErkJggg==',
	)!;
	edit.addImage(0, png, 'image/png', pictureAnchorAt({ row: 0, col: 0 }, 80, 40));
	edit.addShape(0, pictureAnchorAt({ row: 5, col: 0 }, 80, 40), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	expect(edit.groupDrawings(0, [0, 1], 'G')).toBe(0);
	edit.setRangeValues(0, { row: 0, col: 0 }, [['x']]);
	const { report } = await exportXlsxPdf(workbook);
	expect(report.omitted.map(({ kind }) => kind)).toContain('group');
});
