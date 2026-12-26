// A right-to-left worksheet prints from its right edge: the first column, the print titles and the
// row headings on the right, and the next page across holds the columns further left. Compared with
// the same sheet left to right; Excel's own PDF of such a sheet has not been measured.
import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { formatAddress, parseRange } from '../address';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

const R = (ref: string) => parseRange(ref)!;
const MARGIN = 0.7 * 72;
type Edit = ReturnType<typeof createEditSession>;

function book(rows: number, cols: number, change?: (wb: Workbook, edit: Edit) => void) {
	const wb = createWorkbook({ sheets: ['S'] });
	const sheet = wb.sheets[0]!;
	for (let row = 0; row < rows; row++)
		for (let col = 0; col < cols; col++)
			putCell(sheet, row, col, { value: formatAddress({ row, col }) });
	sheet.pageSetup = {
		paperSize: 9,
		margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
	};
	change?.(wb, createEditSession(wb, { recalc: false }));
	return wb;
}

async function pagesOf(wb: Workbook, rightToLeft: boolean, printProfile?: 'calc') {
	wb.sheets[0]!.view.rightToLeft = rightToLeft;
	const { bytes, report } = await exportXlsxPdf(wb, printProfile ? { printProfile } : {});
	const pdf = await openPdf(bytes);
	const pages = await Promise.all(
		Array.from({ length: pdf.pageCount }, (_, i) => pdf.page(i, { images: true })),
	);
	return { pages, report };
}
type Page = Awaited<ReturnType<typeof pagesOf>>['pages'][number];
const span = (page: Page, text: string) => page.spans.find((item) => item.text.trim() === text)!;

it('prints the first column at the right margin and the same cells on each page', async () => {
	const wb = book(70, 14);
	const ltr = await pagesOf(wb, false);
	const rtl = await pagesOf(wb, true);
	expect(rtl.report.notes.join()).not.toMatch(/right-to-left/i);
	const words = ({ pages }: typeof ltr) =>
		pages.map(({ spans }) => spans.map(({ text }) => text.trim()).sort());
	expect(words(rtl)).toEqual(words(ltr));
	expect(rtl.pages.length).toBe(4);

	const [page] = rtl.pages;
	const [a, b] = [span(page!, 'A1'), span(page!, 'B1')];
	const column = b.x - a.x;
	expect(column).toBeLessThan(-40);
	// Text stays aligned to the left of its cell, and the column ends at the right margin.
	expect(a.x - 3 * 0.75 - column).toBeCloseTo(page!.width - MARGIN, 0);
	expect(a.y).toBeCloseTo(span(ltr.pages[0]!, 'A1').y, 2);
});

it('puts the headings and print titles on the right', async () => {
	const wb = book(5, 14, (_wb, edit) => edit.setPrintTitles(0, { columns: { start: 0, end: 0 } }));
	wb.sheets[0]!.printOptions = { headings: true };
	const { pages } = await pagesOf(wb, true);
	expect(pages.length).toBe(2);
	for (const page of pages) {
		const title = span(page, 'A1');
		expect(span(page, '1').x).toBeGreaterThan(title.x);
		expect(span(page, 'A').x).toBeGreaterThan(title.x - 5);
		for (const { text, x } of page.spans)
			if (/^[B-Z]\d$/.test(text.trim())) expect(x, text).toBeLessThan(title.x);
	}
});

it('centres a page as before', async () => {
	const wb = book(2, 2);
	wb.sheets[0]!.printOptions = { horizontalCentered: true };
	const ltr = (await pagesOf(wb, false)).pages[0]!;
	const rtl = (await pagesOf(wb, true)).pages[0]!;
	expect(span(rtl, 'A1').x).toBeCloseTo(span(ltr, 'B1').x, 1);
	expect(span(rtl, 'B1').x).toBeCloseTo(span(ltr, 'A1').x, 1);
});

it('lets text run over the empty cell beside it on the paper', async () => {
	const note = 'A note that is wider than the column it is in';
	const sheet = async (col: number, align: 'left' | 'right') => {
		const wb = book(1, 1, (book, edit) => {
			book.sheets[0]!.rows.clear();
			edit.setCellInput(0, 0, 0, 'edge');
			edit.setCellInput(0, 0, 8, 'far');
			edit.setCellInput(0, 0, col, note);
			edit.applyStyle(0, [{ start: { row: 0, col }, end: { row: 0, col } }], {
				alignment: { horizontal: align },
			});
		});
		const { pages } = await pagesOf(wb, true);
		return pages[0]!;
	};
	// Left-aligned text runs right, over the columns before its own; right-aligned text runs left.
	const left = await sheet(5, 'left');
	const right = await sheet(3, 'right');
	for (const page of [left, right]) expect(page.spans.map((s) => s.text).join('')).toContain(note);
	const from = left.spans.find((s) => s.text.startsWith('A note'))!;
	expect(from.x + from.width).toBeLessThan(span(left, 'edge').x);
	const to = right.spans.find((s) => s.text.startsWith('A note'))!;
	expect(to.x).toBeGreaterThan(span(right, 'far').x);
	expect(to.x + to.width).toBeLessThan(span(right, 'edge').x);
});

it('turns over merges, borders and pictures but not what they hold', async () => {
	const png = encodePng(2, 1, Uint8Array.of(100, 0, 0, 255, 255, 255));
	const wb = book(1, 6, (_wb, edit) => {
		edit.merge(0, R('B3:C4'), 'merge');
		edit.setCellInput(0, 2, 1, 'merged');
		edit.applyStyle(0, [R('B3:B4')], {
			border: { left: { style: 'thick', color: { rgb: 'FFFF0000' } } },
		});
		edit.applyStyle(0, [R('E3')], {
			border: { left: { style: 'thick', color: { rgb: 'FF0000FF' } } },
		});
		edit.addImage(0, png, 'image/png', pictureAnchorAt({ row: 6, col: 1 }, 80, 40));
	});
	const ltr = (await pagesOf(wb, false)).pages[0]!;
	const rtl = (await pagesOf(wb, true)).pages[0]!;
	const turned = (x: number) => ltr.width - x;
	const image = (page: Page) => page.images[0]!;
	expect(image(rtl).x + image(rtl).width).toBeCloseTo(turned(image(ltr).x), 1);
	expect(image(rtl).data).toEqual(image(ltr).data);
	const rules = (page: Page, colour: string) =>
		page.rules
			.filter(({ color, x0, x1 }) => color.toLowerCase() === colour && Math.abs(x1 - x0) < 3)
			.map(({ x0, x1 }) => (x0 + x1) / 2);
	// The left border of a cell is on the side of the column before it, which is now its right.
	for (const colour of ['#ff0000', '#0000ff']) {
		const [from] = rules(ltr, colour);
		const at = rules(rtl, colour);
		expect(at.length).toBeGreaterThan(0);
		for (const x of at) expect(x).toBeCloseTo(turned(from!), 1);
	}
	// The merge covers B and C: its left-aligned text starts at the far edge of column C.
	expect(span(rtl, 'merged').x).toBeCloseTo(span(rtl, 'C1').x, 1);
});

it('still reports the order in the Calc profile', async () => {
	const { report } = await pagesOf(book(2, 2), true, 'calc');
	expect(report.notes.join()).toContain('left-to-right column order');
});
