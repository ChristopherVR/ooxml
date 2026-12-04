import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text: string): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text }],
});
/** A floating table of fixed 100 px rows, as wide as the column so text cannot go beside it. */
const table = (rows: number): LayoutTable => ({
	kind: 'table',
	id: 't',
	widthPx: 600,
	rows: Array.from({ length: rows }, (_, index) => ({
		heightPx: 100,
		heightRule: 'exact' as const,
		cells: [{ paragraphs: [paragraph(`c${index}`, `Row ${index + 1}`)], widthPx: 600 }],
	})),
	floating: {
		relativeFromH: 'margin',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx: 0,
		distance: { topPx: 0, rightPx: 12, bottomPx: 0, leftPx: 0 },
	},
});
const pageOf = (result: ReturnType<typeof layoutDocument>, id: string) =>
	result.pages.findIndex((laid) =>
		laid.columns.some((column) =>
			column.blocks.some((block) => block.kind === 'paragraph' && block.blockId === id),
		),
	);

describe('a line pushed past the page bottom by a wrapping object', () => {
	it('moves to the next page when a floating table fills the rest of its page', () => {
		// 16 rows fill pages 1 and 2 exactly; the text after them starts page 3 (Word's PDF of
		// the LibreOffice floating-table corpus document does the same).
		const result = layoutDocument(
			{ sections: [{ page, blocks: [table(16), paragraph('after', 'After the table.')] }] },
			measurer,
		);
		expect(result.pages).toHaveLength(3);
		expect(pageOf(result, 'after')).toBe(2);
		const placed = result.pages[2]!.columns[0]!.blocks.find((block) => block.kind === 'paragraph');
		expect(placed?.yPx).toBe(0);
	});

	it('still wraps below the table when the line fits under it', () => {
		const result = layoutDocument(
			{ sections: [{ page, blocks: [table(12), paragraph('after', 'After the table.')] }] },
			measurer,
		);
		expect(result.pages).toHaveLength(2);
		expect(pageOf(result, 'after')).toBe(1);
	});
});
