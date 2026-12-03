import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import { layoutSections } from './page-flow';
import type { LayoutDocumentInput, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../units';

// 280 twips = 14 pt = 18.6667 px at 96 dpi.
const LINE_TWIPS = twips(280);
const LINE_PX = (280 / 20) * (96 / 72);

const fixedMeasurer: TextMeasurer = {
	widthOf: (text) => text.length * 8,
	lineHeightOf: () => LINE_PX,
};

function makeParagraph(
	id: string,
	lineCount: number,
	opts: { widowControl?: boolean } = {},
): LayoutParagraph {
	// Explicit newline breaks guarantee exact line count in both 1-column and 2-column widths.
	const text = Array.from({ length: lineCount }, (_, i) => `W${id}L${i}`).join('\n');
	return {
		kind: 'paragraph',
		id,
		runs: [{ text, fontFamily: 'Calibri', fontSizePt: 11 }],
		lineSpacingTwips: LINE_TWIPS,
		lineSpacingRule: 'exact',
		...(opts.widowControl === false ? { widowControl: false } : {}),
	};
}

function pageLines(page: ReturnType<typeof layoutSections>['pages'][number]) {
	return page.columns.map((col) =>
		col.blocks.flatMap((b) => (b.kind === 'paragraph' ? b.lines : [])),
	);
}

describe('Continuous multi-column section edge cases (#566, #567)', () => {
	it('balances the final page when a wrapping picture is on an earlier page', () => {
		const page = {
			widthPx: 600,
			heightPx: 200 + 6 * LINE_PX,
			marginTopPx: 100,
			marginBottomPx: 100,
			marginLeftPx: 50,
			marginRightPx: 50,
		};
		const picture = {
			partName: 'word/media/picture.png',
			contentType: 'image/png',
			widthPx: 12,
			heightPx: 12,
			relativeFromH: 'page' as const,
			relativeFromV: 'page' as const,
			offsetXPx: 575,
			offsetYPx: 110,
		};
		const input: LayoutDocumentInput = {
			sections: [
				{
					page,
					columns: { count: 2, gapPx: 20 },
					blocks: [
						{ ...makeParagraph('anchor', 1), floats: [{ ...picture, wrap: 'square' }] },
						makeParagraph('prefix', 11, { widowControl: false }),
						makeParagraph('left', 2),
						{ ...makeParagraph('right', 2), floats: [{ ...picture, wrap: 'none' }] },
					],
				},
				{ page, break: 'continuous', blocks: [makeParagraph('tail', 1)] },
			],
		};
		const result = layoutDocument(input, fixedMeasurer);
		expect(result.pages.map((p) => p.floats?.map((item) => item.blockId))).toEqual([
			['anchor'],
			['right'],
		]);
		expect(result.pages[1]?.columns.map((col) => col.blocks.map((block) => block.blockId))).toEqual(
			[['left'], ['right'], ['tail']],
		);
	});

	it('applies widow/orphan control to a paragraph following a multi-column section (#566)', () => {
		const pageHeight = 100 + 11 * LINE_PX + 100; // 11-line text area
		const page = {
			widthPx: 600,
			heightPx: pageHeight,
			marginTopPx: 100,
			marginBottomPx: 100,
			marginLeftPx: 50,
			marginRightPx: 50,
		};
		const buildInput = (widowControl?: boolean): LayoutDocumentInput => ({
			sections: [
				{
					page,
					columns: { count: 2, gapPx: 20 },
					// 20 lines in 2 columns = 10 balanced rows on page 1, leaving 1 line of room.
					blocks: [makeParagraph('c1', 10), makeParagraph('c2', 10)],
				},
				{
					page,
					break: 'continuous',
					blocks: [
						makeParagraph('after', 2, widowControl === false ? { widowControl: false } : {}),
					],
				},
			],
		});

		const measurer = fixedMeasurer;
		const withWidow = layoutSections(buildInput(), measurer);
		expect(withWidow.pages).toHaveLength(2);
		// Page 1 must NOT hold an orphan first line of `after`.
		const p1Blocks = withWidow.pages[0]!.columns.flatMap((c) => c.blocks);
		expect(p1Blocks.some((b) => b.blockId === 'after')).toBe(false);
		// Page 2 holds both lines of `after`.
		const p2After = withWidow.pages[1]!.columns.flatMap((c) => c.blocks).filter(
			(b) => b.blockId === 'after',
		);
		expect(p2After.flatMap((b) => (b.kind === 'paragraph' ? b.lines : []))).toHaveLength(2);

		// Control: with widowControl disabled, line 1 stays on page 1 and line 2 goes to page 2.
		const withoutWidow = layoutSections(buildInput(false), measurer);
		expect(withoutWidow.pages).toHaveLength(2);
		const p1After = withoutWidow.pages[0]!.columns.flatMap((c) => c.blocks).filter(
			(b) => b.blockId === 'after',
		);
		expect(p1After.flatMap((b) => (b.kind === 'paragraph' ? b.lines : []))).toHaveLength(1);
	});

	it('starts a multi-column section cleanly on page 2 with balanced columns when page 1 is full (#567)', () => {
		const pageHeight = 100 + 20 * LINE_PX + 100; // 20-line text area
		const page = {
			widthPx: 600,
			heightPx: pageHeight,
			marginTopPx: 100,
			marginBottomPx: 100,
			marginLeftPx: 50,
			marginRightPx: 50,
		};
		const input: LayoutDocumentInput = {
			sections: [
				{
					page,
					// 7 one-column paragraphs totaling exactly 20 lines (fills page 1).
					blocks: [
						makeParagraph('p1', 3),
						makeParagraph('p2', 3),
						makeParagraph('p3', 3),
						makeParagraph('p4', 3),
						makeParagraph('p5', 3),
						makeParagraph('p6', 3),
						makeParagraph('p7', 2),
					],
				},
				{
					page,
					break: 'continuous',
					columns: { count: 2, gapPx: 20 },
					// Four 6-line paragraphs = 24 lines total.
					blocks: [
						makeParagraph('m1', 6),
						makeParagraph('m2', 6),
						makeParagraph('m3', 6),
						makeParagraph('m4', 6),
					],
				},
				{
					page,
					break: 'continuous',
					blocks: [makeParagraph('tail', 1)],
				},
			],
		};

		const result = layoutSections(input, fixedMeasurer);
		expect(result.pages).toHaveLength(2);

		// Page 1 has ONLY the 20 one-column lines, nothing below the bottom margin.
		const p1 = result.pages[0]!;
		expect(p1.columns).toHaveLength(1);
		const p1Lines = pageLines(p1)[0]!;
		expect(p1Lines).toHaveLength(20);
		const p1Blocks = p1.columns[0]!.blocks;
		expect(p1Blocks.some((b) => b.blockId.startsWith('m'))).toBe(false);

		// Page 2 has the two-column section balanced (12 lines left, 12 lines right) plus `tail`.
		const p2 = result.pages[1]!;
		const colLines = pageLines(p2);
		expect(colLines[0]!.length).toBe(12);
		expect(colLines[1]!.length).toBe(12);
	});
});
