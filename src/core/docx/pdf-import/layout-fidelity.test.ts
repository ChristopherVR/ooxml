import { describe, expect, it } from 'vitest';
import { assemble } from './assemble';
import { plainTabStops } from './leaders';
import { pageLines } from './lines';
import { writePackage } from './package';
import { buildParagraphs } from './paragraphs';
import { extractStories } from './stories';
import type { PdfFontInfo, PdfTextSpan } from '../../pdf/index';
import { loadDocx } from '../index';

const CALIBRI: PdfFontInfo = {
	name: 'Calibri',
	family: 'Calibri',
	bold: false,
	italic: false,
	serif: false,
	monospace: false,
};

function span(
	text: string,
	x: number,
	y: number,
	width: number,
	fontSize = 11,
	font: PdfFontInfo = CALIBRI,
): PdfTextSpan {
	return { text, x, y, width, fontSize, font, color: '#000000', angle: 0, rise: 0 };
}

describe('PDF import layout fidelity (#570, #571, #572, #573, #577)', () => {
	it('keeps the right edge at or beyond the widest line even with a trailing space (#570)', () => {
		// Last span is "to " (width 12 pt, trailing space ~2.5 pt, NOT 1/3 = 4 pt).
		const { lines } = pageLines(0, [
			span('progress of the project and ', 70.8, 100, 426.55),
			span('to ', 497.35, 100, 12.0),
		]);
		// True ink end is ~506.27..509.35, never shrunk by 4 pt to 505.35.
		expect(lines[0]!.right).toBeGreaterThanOrEqual(506.2);
		const area = { left: 70.8, right: lines[0]!.right };
		const { sections } = assemble(
			[{ width: 595.3, height: 841.9, lines, pictures: [] }],
			area,
			11,
			[],
		);
		const textAreaRight = sections[0]!.width - sections[0]!.margins.right;
		expect(textAreaRight).toBeGreaterThanOrEqual(lines[0]!.right);
	});

	it('preserves 14.52 pt Calibri 11 line pitch as w:line="259" instead of rounding to 264 (#571)', async () => {
		const spans: PdfTextSpan[] = [];
		for (let i = 0; i < 4; i++) {
			spans.push(
				span(`Line ${i + 1} of paragraph text filling to margin.`, 70.8, 100 + i * 14.52, 430),
			);
		}
		const { lines } = pageLines(0, spans);
		const blocks = buildParagraphs(lines, { left: 70.8, right: 505 }, 11);
		expect(blocks).toHaveLength(1);
		expect(Math.round(blocks[0]!.lineSpacing * 240)).toBe(259);
	});

	it('does not set the bottom margin of a one-page PDF just under the last line (#572)', () => {
		const { lines } = pageLines(0, [
			span('First line near top', 70.8, 90, 200),
			span('Last line on a short page', 70.8, 161.8, 200),
		]);
		const area = { left: 70.8, right: 520 };
		const { sections } = assemble(
			[{ width: 595.3, height: 841.9, lines, pictures: [] }],
			area,
			11,
			[],
		);
		// Bottom margin matches top margin (~79 pt), NOT 280.6 pt (height / 3).
		expect(sections[0]!.margins.bottom).toBeCloseTo(sections[0]!.margins.top, 1);
		expect(sections[0]!.margins.bottom).toBeLessThan(100);
	});

	it('writes explicit left and right tab stops for plain tabs (#573)', async () => {
		const area = { left: 70.8, right: 524.4 }; // 453.6 pt = 9072 twips wide
		const { lines } = pageLines(0, [
			// Left tab stop at 155.85 pt -> 85.05 pt from left = 1701 twips
			span('Article 1', 70.8, 100, 42),
			span('Purpose of the review', 155.85, 100, 120),
			// Right-aligned date ending at 524.4 pt -> 453.6 pt from left = 9072 twips
			span('Reference: DOC-001', 70.8, 130, 100),
			span('2026-12-01', 462.7, 130, 61.7),
		]);
		const blocks = buildParagraphs(lines, area, 11);
		plainTabStops(blocks, area);

		expect(blocks).toHaveLength(2);
		expect(blocks[0]!.tabs).toHaveLength(1);
		expect(blocks[0]!.tabs![0]!.align).toBe('left');
		expect(Math.round(blocks[0]!.tabs![0]!.position * 20)).toBe(1701);

		expect(blocks[1]!.tabs).toHaveLength(1);
		expect(blocks[1]!.tabs![0]!.align).toBe('right');
		expect(Math.round(blocks[1]!.tabs![0]!.position * 20)).toBe(9072);

		// Verify they round-trip through writePackage -> loadDocx.
		const docx = await writePackage({
			blocks,
			sections: [
				{
					width: 595.3,
					height: 841.9,
					margins: { top: 72, right: 70.9, bottom: 72, left: 70.8 },
					header: 36,
					footer: 36,
					start: 0,
				},
			],
			stories: [],
			defaults: { family: 'Calibri', size: 11 },
			properties: {},
		});
		const { model } = await loadDocx(docx);
		const p0 = model.blocks[0]!;
		const p1 = model.blocks[1]!;
		expect(p0.type).toBe('paragraph');
		expect(p1.type).toBe('paragraph');
		if (p0.type === 'paragraph' && p1.type === 'paragraph') {
			expect(p0.tabStops?.[0]).toMatchObject({ align: 'left', posTwips: 1701 });
			expect(p1.tabStops?.[0]).toMatchObject({ align: 'right', posTwips: 9072 });
		}
	});

	it('keeps a right tab stop whose text ends just past the text area inside it', () => {
		const area = { left: 70.8, right: 524.4 };
		const { lines } = pageLines(0, [
			span('Item 1', 70.8, 100, 30),
			// Ends 2 pt past the right edge of the text area, within the right-alignment tolerance.
			span('Page 12', 486.4, 100, 40),
		]);
		const blocks = buildParagraphs(lines, area, 11);
		plainTabStops(blocks, area);
		expect(blocks[0]!.tabs).toHaveLength(1);
		expect(blocks[0]!.tabs![0]!.align).toBe('right');
		expect(blocks[0]!.tabs![0]!.position).toBeCloseTo(area.right - area.left, 5);
	});

	it('detects right and center alignment in headers and footers instead of left indents (#577)', () => {
		// Two A4 pages: ragged-right body ends at 507 pt, while header is right-aligned at 524.5 pt
		// and footer is centred on the page (midpoint 297.65 pt).
		const makePage = (idx: number) => ({
			height: 841.9,
			lines: pageLines(idx, [
				span('Confidential Report', 424.5, 45, 100), // ends at 524.5 pt
				span('Body line that stops short of margin', 70.8, 120, 436.2), // ends at 507 pt
				span(`Page ${idx + 1} of 2`, 267.65, 805, 60), // centred at 297.65 pt
			]).lines,
		});
		const pages = [makePage(0), makePage(1)];
		const repeated = extractStories(pages);
		expect(repeated).toHaveLength(2);

		const storyArea = { left: 70.8, right: 507 };
		const header = repeated.find((s) => s.kind === 'header')!;
		const footer = repeated.find((s) => s.kind === 'footer')!;
		const headerBlocks = buildParagraphs(header.lines, storyArea, 11, { pageWidth: 595.3 });
		const footerBlocks = buildParagraphs(footer.lines, storyArea, 11, { pageWidth: 595.3 });

		expect(headerBlocks[0]!.align).toBe('right');
		expect(headerBlocks[0]!.indentLeft).toBe(0);
		expect(footerBlocks[0]!.align).toBe('center');
		expect(footerBlocks[0]!.indentLeft).toBe(0);
	});
});
