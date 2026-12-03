import { expect, it } from 'vitest';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph, LayoutSection } from './input';

const page: LayoutPageGeometry = {
	widthPx: 400,
	heightPx: 1000,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const paragraph = (id: string): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: 'several words that wrap over a few lines in a narrow column' }],
});

/** Lays out two columns followed by a section of `type`, counting text measurements. */
function measured(type: 'continuous' | 'nextPage') {
	let calls = 0;
	const measurer: TextMeasurer = {
		widthOf: (text) => {
			calls++;
			return text.length * 5;
		},
		lineHeightOf: () => 20,
	};
	const sections: LayoutSection[] = [
		{
			page,
			columns: { count: 2, gapPx: 10 },
			blocks: Array.from({ length: 12 }, (_, i) => paragraph(`p${i}`)),
		},
		{ page, break: type, blocks: [paragraph('after')] },
	];
	const result = layoutSections({ sections }, measurer);
	return { calls, result };
}

it('measures each paragraph once across the column balancing trials (#700)', () => {
	const balanced = measured('continuous');
	const plain = measured('nextPage');
	// Balancing tries up to 17 column heights: before #700 each trial measured every paragraph.
	expect(balanced.calls).toBeLessThan(plain.calls * 1.5);
	const columns = balanced.result.pages[0]?.columns ?? [];
	const ids = (index: number) => columns[index]?.blocks.map((block) => block.blockId);
	expect(ids(0)).toEqual(['p0', 'p1', 'p2', 'p3', 'p4', 'p5']);
	expect(ids(1)).toEqual(['p6', 'p7', 'p8', 'p9', 'p10', 'p11']);
	expect(balanced.result.pages).toHaveLength(1);
});
