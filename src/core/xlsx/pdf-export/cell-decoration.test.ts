import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read';
import { pictureResult, type CellPicture } from '../rich-values';
import { createWorkbook } from '../workbook';
import { cellPictureBox } from './paint-cell-decoration';
import { exportXlsxPdf } from './index';

const exported = async (workbook: Parameters<typeof exportXlsxPdf>[0]) => {
	const { bytes, report } = await exportXlsxPdf(workbook);
	return { report, page: await (await openPdf(bytes)).page(0, { images: true }) };
};

it('prints the icons of an icon set in the Excel profile', async () => {
	const workbook = await loadXlsx(
		readFileSync(new URL('../__fixtures__/excel-features.xlsx', import.meta.url)),
	);
	const { page, report } = await exported(workbook);
	expect(report.omitted.map(({ kind }) => kind)).not.toContain('cell decoration');
	expect(page.spans.map(({ text }) => text)).toEqual(expect.arrayContaining(['3.75', '93.75']));
	expect(page.paths?.length).toBeGreaterThan(0);
});

it('prints a column sparkline in the Excel profile', async () => {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	edit.setRangeValues(0, { row: 0, col: 0 }, [[2, -1, 3]]);
	edit.setCellValue(1, 0, 6, 'After');
	edit.createSparklineGroup(1, 'Data!A1:C1', parseRange('F1')!, {
		type: 'column',
		negative: true,
		colorSeries: { rgb: '376092' },
		colorNegative: { rgb: 'D00000' },
	});
	const { bytes, report } = await exportXlsxPdf(workbook, { sheets: [1] });
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	const bars = page.rules.filter(({ kind, filled, x0 }) => kind === 'rect' && filled && x0 > 200);
	expect(bars.map(({ color }) => color)).toEqual(['#376092', '#d00000', '#376092']);
});

it('reports a sparkline beyond the printed range unless a print area is set', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setRangeValues(0, { row: 0, col: 0 }, [[2, 1, 3]]);
	edit.createSparklineGroup(0, 'Sheet1!A1:C1', parseRange('H1')!, { type: 'column' });
	const kinds = async () => (await exportXlsxPdf(workbook)).report.omitted.map(({ kind }) => kind);
	expect(await kinds()).toEqual(['cell decoration']);
	edit.setPageSetup(0, { printArea: parseRange('A1:C1')! });
	expect(await kinds()).toEqual([]);
});

it('prints a merge across pages with one picture, not one per page', async () => {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	putCell(workbook.sheets[0]!, 0, 0, { value: pictureResult(picture({ sizing: 1 })), styleId: 0 });
	edit.merge(0, parseRange('A1:A100')!, 'merge');
	const { bytes, report } = await exportXlsxPdf(workbook);
	expect(report.pages).toBeGreaterThan(1);
	const pdf = await openPdf(bytes);
	const heights = [];
	for (let i = 0; i < report.pages; i++) {
		const image = (await pdf.page(i, { images: true })).images[0]!;
		// The box is what the page's clip shows; `crop` says how much of the picture that is.
		const { top, bottom } = image.crop ?? { top: 0, bottom: 0 };
		heights.push(image.height / (1 - top - bottom));
	}
	// Every page places the same whole picture and clips it to its own part.
	expect(new Set(heights.map(Math.round)).size).toBe(1);
	expect(heights[0]).toBeGreaterThan(1000);
});

const picture = (over: Partial<CellPicture> = {}): CellPicture => ({
	bytes: encodePng(2, 1, Uint8Array.of(0, 255, 0, 255, 0, 0)),
	mimeType: 'image/png',
	pixelWidth: 2,
	pixelHeight: 1,
	altText: 'Swatch',
	sizing: 0,
	...over,
});

it('prints an in-cell picture fitted and centred in its cell', async () => {
	const workbook = createWorkbook();
	putCell(workbook.sheets[0]!, 0, 0, { value: pictureResult(picture()), styleId: 0 });
	const { page, report } = await exported(workbook);
	expect(report.omitted).toEqual([]);
	expect(page.images).toHaveLength(1);
	// Twice as wide as the default row is high, which Excel prints at 14.52 pt.
	expect(page.images?.[0]?.width).toBeCloseTo(29.04, 1);
});

it('places each IMAGE sizing as the grid does', () => {
	const box = { x: 10, y: 5, w: 60, h: 20 };
	expect(cellPictureBox(picture(), box)).toEqual({ x: 20, y: 5, w: 40, h: 20 });
	expect(cellPictureBox(picture({ sizing: 1 }), box)).toEqual(box);
	expect(cellPictureBox(picture({ sizing: 2 }), box)).toEqual({ x: 10, y: 5, w: 2, h: 1 });
	expect(cellPictureBox(picture({ sizing: 3, height: 10 }), box)).toEqual({
		x: 10,
		y: 5,
		w: 20,
		h: 10,
	});
});

it('prints a plain picture outline and reports a dashed one', async () => {
	for (const dash of [undefined, 'dash'] as const) {
		const workbook = createWorkbook();
		const edit = createEditSession(workbook);
		const png = encodePng(1, 1, Uint8Array.of(0, 255, 0));
		edit.addImage(0, png, 'image/png', pictureAnchorAt({ row: 0, col: 0 }, 80, 40));
		const drawing = workbook.sheets[0]?.drawings[0];
		if (drawing?.kind !== 'image') throw new Error('Missing test image');
		drawing.line = {
			fill: { kind: 'solid', color: { kind: 'srgb', value: 'FF0000', transforms: [] } },
			widthEmu: 19050,
			...(dash && { dash }),
		};
		const { report } = await exported(workbook);
		const notes = report.notes.join('\n');
		if (dash) expect(notes).toContain('Some worksheet picture effects were left out.');
		else expect(notes).not.toContain('picture effects');
	}
});
