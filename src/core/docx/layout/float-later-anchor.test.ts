import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import type { Exclusion } from './wrap';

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
	// The anchors carry a picture; its wrap comes from the previous pass (`exclusions`).
	...(id.startsWith('anchor')
		? { floats: [{ partName: 'a.png', contentType: 'image/png', widthPx: 600, heightPx: 100 }] }
		: {}),
});
// A full-width wrap from the previous pass, placed 10 px under its anchor's frame top `origin`.
const wrap = (anchorBlockId: string, origin: number): Exclusion => ({
	xPx: 100,
	yPx: origin + 10,
	widthPx: 600,
	heightPx: 100,
	topAndBottom: true,
	anchorBlockId,
	anchorOriginPx: origin,
});
const lineTops = (blocks: readonly { blockId: string; yPx: number }[], id: string) => {
	const box = blocks.find((block) => block.blockId === id) as
		| { yPx: number; lines: { yPx: number }[] }
		| undefined;
	return box?.lines.map((line) => box.yPx + line.yPx);
};

describe('wraps of pictures that sit under the top of their anchor paragraph', () => {
	const blocks = [paragraph('item', 'x\nx\nx'), paragraph('anchor', ''), paragraph('after', 'x')];
	// 2139: each item's ruled answer box (topAndBottom, 8 pt under its empty anchor) moved down
	// once the boxes above it took their room; the item before it was laid out around the box's
	// place in the previous pass and its second line dropped 57 pt. Word keeps the item together.
	it('leave the text before the anchor alone, wherever the previous pass put them', () => {
		const stale = new Map([[0, [wrap('anchor', 120)]]]);
		const { pages } = layoutSections({ sections: [{ page, blocks }] }, measurer, stale);
		expect(lineTops(pages[0]!.columns[0]!.blocks, 'item')).toEqual([0, 20, 40]);
	});
	// 2465: a chart's anchor moved between passes; its wrap follows the anchor as placed now.
	it('move with their anchor to where this pass placed it', () => {
		const stale = new Map([[0, [wrap('anchor', 300)]]]);
		const { pages } = layoutSections({ sections: [{ page, blocks }] }, measurer, stale);
		// The anchor's frame now starts 60 px down: the wrap covers 70..170, the anchor's empty line
		// goes under it (170..190) and the next paragraph follows.
		const placed = pages[0]!.columns[0]!.blocks;
		expect(lineTops(placed, 'anchor')).toEqual([170]);
		expect(lineTops(placed, 'after')).toEqual([190]);
	});
});
