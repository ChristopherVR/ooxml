import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutSection, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text = 'text') => ({
	kind: 'paragraph' as const,
	id,
	runs: [{ text }],
});
// A floating table wider than the text, raised above its anchor (10: w:tblpY -1026).
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 640,
	rows: [0, 1, 2].map((index) => ({
		cells: [{ paragraphs: [paragraph(`c${index}`, 'cell')], widthPx: 640 }],
	})),
	floating: {
		relativeFromH: 'margin',
		offsetXPx: -20,
		relativeFromV: 'paragraph',
		offsetYPx: -20,
		distance: { topPx: 0, rightPx: 9, bottomPx: 0, leftPx: 9 },
	},
};

function layout(columns: number, sectionMark = true) {
	const sections: LayoutSection[] = [
		{
			page,
			columns: { count: columns, gapPx: 48 },
			blocks: [
				table,
				// The adapter flags the empty mark of the break; a mark with text stays an ordinary paragraph.
				{
					...paragraph('mark', sectionMark ? '' : 'X'),
					...(sectionMark ? { afterTableSectionBreak: true } : {}),
				},
			] as LayoutBlock[],
		},
		{
			page,
			blocks: [paragraph('next')],
			break: 'continuous',
			endsDocument: true,
		},
	];
	const { pages } = layoutDocument({ sections }, measurer);
	const find = (id: string) =>
		pages[0]!.columns.flatMap((c) => c.blocks).find((b) => b.blockId === id)!;
	const t = find('t');
	return {
		tableBottom: t.yPx + t.heightPx,
		mark: find('mark'),
		next: find('next'),
	};
}

describe('the empty mark of a section break in columns, right after a floating table', () => {
	// R-sect-flottant-2 (Word 16): in two columns the mark stays at the top of its column under the
	// table and the next section starts at the bottom of the table (10: « CONVENTION » 13.8 pt higher).
	it('lies under the table instead of wrapping below it', () => {
		const { tableBottom, mark, next } = layout(2);
		expect(mark.yPx).toBeCloseTo(0);
		expect(mark.heightPx).toBeCloseTo(20);
		// The next section's line is the first one below the table.
		expect(next.yPx + next.heightPx).toBeCloseTo(tableBottom + 20);
	});

	it('still goes below the table in one column or when it holds text', () => {
		for (const [columns, sectionMark] of [
			[1, true],
			[2, false],
		] as const) {
			const { tableBottom, mark, next } = layout(columns, sectionMark);
			expect(mark.yPx + mark.heightPx).toBeGreaterThan(tableBottom);
			expect(next.yPx + next.heightPx).toBeCloseTo(tableBottom + 40);
		}
	});
});
