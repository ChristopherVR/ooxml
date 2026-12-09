import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutTable } from './input';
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
const paragraph = (id: string, text = 'text') => ({
	kind: 'paragraph' as const,
	id,
	runs: [{ text }],
});
const table = (id: string, rows: number, offsetYPx: number): LayoutTable => ({
	kind: 'table',
	id,
	widthPx: 600,
	rows: Array.from({ length: rows }, (_, index) => ({
		cells: [{ paragraphs: [paragraph(`${id}c${index}`, 'cell')], widthPx: 600 }],
	})),
	floating: {
		relativeFromH: 'margin',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx,
		distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 0 },
	},
});

describe('a negative-offset floating table that overlaps the floating table above it', () => {
	// 2486: the second frame starts 1 pt inside the first one's bottom (w:tblpY -241) and Word
	// keeps it on that page; its own wrap pushes the empty paragraph before its anchor below it.
	it('stays on the page where its anchor first fell', () => {
		const blocks: LayoutBlock[] = [
			table('t1', 10, 0),
			paragraph('p1', ''),
			table('t2', 25, -30),
			paragraph('p2'),
		];
		const { pages } = layoutDocument({ sections: [{ page, blocks }] }, measurer);
		const at = (id: string) =>
			pages.findIndex((p) => p.columns.some((c) => c.blocks.some((b) => b.blockId === id)));
		expect(at('t2')).toBe(0);
		const t2 = pages[0]!.columns[0]!.blocks.find((b) => b.blockId === 't2')!;
		expect(t2.yPx).toBeCloseTo(190);
		expect(pages).toHaveLength(1);
	});
});
