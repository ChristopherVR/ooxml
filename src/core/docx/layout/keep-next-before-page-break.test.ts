import { describe, expect, it } from 'vitest';
import { createFakeMeasurer, layoutSections } from './index';
import type { LayoutBlock, LayoutDocumentInput, LayoutParagraph, LayoutTable } from './input';
import { NO_TWIPS, pxToTwips } from './units';

const measurer = createFakeMeasurer();

// Usable column height = 400 px; with an exact line height of 20 px a page holds 20 lines.
const PAGE = {
	widthPx: 500,
	heightPx: 500,
	marginTopPx: 50,
	marginBottomPx: 50,
	marginLeftPx: 50,
	marginRightPx: 50,
};

function p(id: string, text: string, opts: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		lineSpacingTwips: pxToTwips(20),
		lineSpacingRule: 'exact',
		spacingBeforeTwips: NO_TWIPS,
		spacingAfterTwips: NO_TWIPS,
		widowControl: true,
		runs: [{ text, fontSizePt: 12 }],
		...opts,
	};
}

function pageParagraphIds(blocks: LayoutBlock[]): string[][] {
	const input: LayoutDocumentInput = { sections: [{ page: PAGE, blocks }] };
	return layoutSections(input, measurer).pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [block.blockId]
					: block.rows.map((row) => `row:${row.cells[0]?.[0]?.blockId ?? ''}`),
			),
		),
	);
}

/** 19 lines, then a keepNext heading on the last line of the page, then `next` and one more line. */
function headingAtFootBefore(next: LayoutBlock): LayoutBlock[] {
	const blocks: LayoutBlock[] = [];
	for (let i = 1; i <= 19; i++) blocks.push(p(`P${i}`, `P${i}`));
	blocks.push(p('H', 'Heading', { keepNext: true }), next, p('After', 'After'));
	return blocks;
}

describe('keepNext before a paragraph that starts a page', () => {
	// Word 16 (compatibility modes 14 and 15) leaves the heading at the foot of its page when the
	// paragraph it is kept with starts the next page anyway; it moves it otherwise.
	it('leaves a keepNext heading on its page when the next paragraph has pageBreakBefore', () => {
		const pages = pageParagraphIds(headingAtFootBefore(p('N', 'Next', { pageBreakBefore: true })));
		expect(pages).toHaveLength(2);
		expect(pages[0]?.at(-1)).toBe('H');
		expect(pages[1]?.[0]).toBe('N');
	});

	it('leaves it there when the next paragraph opens with a page break', () => {
		const next = p('N', '', {
			runs: [
				{ text: '', fontSizePt: 12, breakAfter: 'page' },
				{ text: 'Next', fontSizePt: 12 },
			],
		});
		const pages = pageParagraphIds(headingAtFootBefore(next));
		expect(pages).toHaveLength(2);
		// The break itself ends page 1, after the heading; the text goes on at the top of page 2.
		expect(pages[0]?.slice(-2)).toEqual(['H', 'N']);
		expect(pages[1]?.[0]).toBe('N');
	});

	it('leaves it there when the next table starts with pageBreakBefore', () => {
		const table: LayoutTable = {
			kind: 'table',
			id: 'table',
			rows: [{ cells: [{ paragraphs: [p('row', 'Row', { pageBreakBefore: true })] }] }],
		};
		const pages = pageParagraphIds(headingAtFootBefore(table));
		expect(pages[0]?.at(-1)).toBe('H');
		expect(pages[1]?.[0]).toBe('row:row');
	});

	it('still moves the heading when the next paragraph has no page break', () => {
		const pages = pageParagraphIds(headingAtFootBefore(p('N', 'Next')));
		expect(pages[0]?.at(-1)).toBe('P19');
		expect(pages[1]?.slice(0, 2)).toEqual(['H', 'N']);
	});
});
