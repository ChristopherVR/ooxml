// Rich text and header pictures against the PDF real Excel exports from the same workbook
// (`__fixtures__/generate-excel-rich-print.ps1 -Pdf`). Values in points, from the top left.
import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read';
import { exportXlsxPdf } from './index';

const fixture = (name: string) =>
	loadXlsx(new Uint8Array(readFileSync(new URL(`../__fixtures__/${name}`, import.meta.url))));

async function exportPage(name: string, page = 0) {
	const { bytes, report } = await exportXlsxPdf(await fixture(name));
	return { report, ...(await (await openPdf(bytes)).page(page)) };
}

it('prints each rich-text run in its own font, size, colour and script position', async () => {
	const { spans, report } = await exportPage('excel-rich-print.xlsx');
	const span = (text: string) => {
		const found = spans.find((candidate) => candidate.text === text);
		if (!found) throw new Error(`No span "${text}" in ${spans.map((s) => s.text).join('|')}`);
		return found;
	};
	expect(report.notes.join('\n')).not.toMatch(/Rich cell text|picture was left out/u);
	expect(span('Bold ').font.bold).toBe(true);
	expect(span('italic ').font.italic).toBe(true);
	expect(span('red ').color).toBe('#ff0000');
	expect(span('big').fontSize).toBeCloseTo(18);
	// Excel: the run without `scheme` prints in Cambria, not the cell's theme font.
	expect(span(' Cambria').font.serif).toBe(true);
	const base = span('E = mc');
	const [superscript, subscript] = spans.filter((candidate) => candidate.text === '2');
	// Excel: 7.32 pt scripts, the superscript 5.52 pt above and the subscript 2.16 pt below.
	expect(superscript!.fontSize).toBeCloseTo(7.33, 1);
	expect(Math.abs(superscript!.y - base.y)).toBeCloseTo(5.5, 1);
	expect(Math.abs(subscript!.y - base.y)).toBeCloseTo(2.2, 1);
	expect(span('blue').color).toBe('#0000ff');
	expect(span('green').color).toBe('#008000');
	// B7 wraps into three lines starting at the same edge (Excel, with Aptos Narrow: "Wrapped
	// rich text that | spans several lines of | the cell"; the test fonts break elsewhere).
	const wrappedStart = span('Wrapped rich text').x;
	const baselines = [
		...new Set(
			spans
				.filter(({ x, y }) => y > span('Wrapped rich text').y - 1 && x >= wrappedStart - 0.01)
				.filter(({ y }) => y < span('cell').y + 1)
				.map(({ y }) => Math.round(y * 100) / 100),
		),
	].sort((a, b) => a - b);
	expect(baselines).toHaveLength(3);
	expect(span('spans several').color).toBe('#c00000');
	expect(span('cell').fontSize).toBeCloseTo(14);
	// Excel: 15.24 pt between 11 pt lines, 18.24 pt down to the line with a 14 pt run.
	expect(baselines[1]! - baselines[0]!).toBeCloseTo(15.24, 1);
	expect(baselines[2]! - baselines[1]!).toBeCloseTo(18.24, 0);
	// The centred cell's two lines centre independently.
	const first = span('First line');
	const second = span('second');
	const secondEnd = span(' line centred');
	expect(first.x + first.width / 2).toBeCloseTo((second.x + secondEnd.x + secondEnd.width) / 2, 0);
});

it('underlines and strikes only the runs that set it, not the cell font', async () => {
	const { spans, rules } = await exportPage('excel-rich-print.xlsx');
	const line = spans.filter(
		(span) => Math.abs(span.y - spans.find((s) => s.text.startsWith('under'))!.y) < 1,
	);
	const top = Math.min(...line.map((span) => span.y)) - 12;
	const bottom = Math.max(...line.map((span) => span.y)) + 4;
	const marks = rules.filter((rule) => rule.y0 > top && rule.y0 < bottom && rule.x0 < 300);
	// Excel: one underline, two for the double underline, one strike, nothing under Cambria.
	expect(marks).toHaveLength(4);
	const cambria = spans.find((span) => span.text === ' Cambria')!;
	expect(marks.every((rule) => Math.max(rule.x0, rule.x1) < cambria.x + 0.01)).toBe(true);
});

it('prints header and footer pictures at Excel’s printed size and section', async () => {
	const { images, spans } = await exportPage('excel-rich-print.xlsx');
	const sorted = [...images].sort((a, b) => a.y - b.y || a.x - b.x);
	expect(sorted).toHaveLength(3);
	const [left, center, footer] = sorted.map(({ x, y, width, height }) => ({ x, y, width, height }));
	// Excel's PDF: LH at 50.4, 21.6 printing 73.8 x 37.8 for 72 x 36 pt.
	expect(left!.x).toBeCloseTo(50.4, 1);
	expect(left!.y).toBeCloseTo(21.6, 1);
	expect(left!.width).toBeCloseTo(73.8, 1);
	expect(left!.height).toBeCloseTo(37.8, 1);
	// CH follows "Report " and sits 23.64 pt down; 45 x 22.5 pt prints 23.64 high.
	const report = spans.find((span) => span.text.startsWith('Report'))!;
	expect(center!.x).toBeCloseTo(report.x + report.width, 0);
	expect(center!.y).toBeCloseTo(23.64, 0);
	expect(center!.height).toBeCloseTo(23.64, 1);
	// RF ends on the right and footer margins (561.6, 770.4); 45 pt prints 46.2 wide.
	expect(footer!.x + footer!.width).toBeCloseTo(561.6, 1);
	expect(footer!.y + footer!.height).toBeCloseTo(770.4, 1);
	expect(footer!.width).toBeCloseTo(46.2, 1);
});

it('uses the first-page and even-page header pictures for those pages', async () => {
	const workbook = await fixture('excel-header-images.xlsx');
	const edit = createEditSession(workbook);
	edit.setCellValue(0, 120, 0, 'Third page');
	const { bytes, report } = await exportXlsxPdf(workbook);
	expect(report.pages).toBe(3);
	const pdf = await openPdf(bytes);
	const pictures = async (page: number) =>
		(await pdf.page(page)).images.map(({ x, y }) => ({ x: Math.round(x), top: y < 396 }));
	// First page: only the first-page left header picture.
	expect(await pictures(0)).toEqual([{ x: 50, top: true }]);
	// Page 2 (even): no even header, only the even right footer picture.
	expect(await pictures(1)).toEqual([{ x: expect.any(Number), top: false }]);
	// Page 3 (odd): default header pictures and the centre footer picture.
	const odd = await pictures(2);
	expect(odd.filter(({ top }) => top)).toHaveLength(2);
	expect(odd.filter(({ top }) => !top)).toHaveLength(1);
});

it('reports a header picture it cannot decode instead of failing the export', async () => {
	const workbook = await fixture('excel-rich-print.xlsx');
	const parts = new Map(workbook.source!.parts);
	const image = workbook.sheets[0]!.headerFooterImages!.LH!;
	parts.set(image.partName, new Uint8Array([1, 2, 3]));
	const { report } = await exportXlsxPdf({ ...workbook, source: { ...workbook.source!, parts } });
	expect(report.notes).toContain('Rich: A header or footer picture was left out.');
});
