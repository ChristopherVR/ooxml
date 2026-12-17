import { describe, expect, it } from 'vitest';
import { signedTwips, twips } from '../index';
import { balanceColumns } from './balance-columns';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph, LayoutSection } from './input';
import type { LayoutPageBox } from './result';

// Word evidence: fixtures/balance-columns/word-probes.json (Word 16, probe-word.ps1). Its 14 pt
// lines are 20 px lines here; a 1000 px page whose first section leaves 975 px below 'before'.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page: LayoutPageGeometry = {
	widthPx: 400,
	heightPx: 1000,
	marginTopPx: 0,
	marginBottomPx: 5,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const lines = (
	id: string,
	count: number,
	before = 0,
	extra: Partial<LayoutParagraph> = {},
): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	widowControl: false,
	spacingBeforeTwips: twips(before),
	runs: [{ text: Array.from({ length: count }, (_, i) => `${id}-${i}`).join('\n') }],
	...extra,
});
const exact = (id: string, count: number, pt: number, extra: Partial<LayoutParagraph> = {}) => ({
	...lines(id, count, 0, extra),
	lineSpacingTwips: signedTwips(Math.round(pt * 20)),
	lineSpacingRule: 'exact' as const,
});

/** The band's columns on each page, as [page, lines, first line top]; `bandBottom` is its own margin. */
function band(blocks: LayoutParagraph[], bandBottom = page.marginBottomPx) {
	const own = { ...page, marginBottomPx: bandBottom };
	const sections: LayoutSection[] = [
		{ page, blocks: [lines('before', 1)] },
		{ page: own, break: 'continuous', columns: { count: 2, gapPx: 10 }, blocks },
		{ page: own, break: 'continuous', blocks: [lines('after', 1)] },
	];
	const { pages } = layoutSections({ sections }, measurer);
	return pages.flatMap((result) =>
		result.columns
			.filter((column) => column.sectionIndex === 1)
			.map((column) => {
				const boxes = column.blocks.flatMap((box) => (box.kind === 'paragraph' ? [box] : []));
				const first = boxes[0];
				return [
					result.index,
					boxes.reduce((sum, box) => sum + box.lines.length, 0),
					first ? first.yPx + (first.lines[0]?.yPx ?? 0) : undefined,
				];
			}),
	);
}

describe('a keep-together group taller than the balanced height (Word 16)', () => {
	it('grows the band until one column holds the group whole', () => {
		// K1 [2][6 kept together]: the ideal 4 + 4 split cannot hold 6 lines in either column.
		expect(band([lines('a', 2), lines('b', 6, 0, { keepLines: true })])).toEqual([
			[0, 2, 20],
			[0, 6, 20],
		]);
	});
	it('does not let the second column run longer than the first', () => {
		// K2 [4][3 kept together][4]: not 4 / 7 at the ideal 6 lines but 7 / 4.
		const blocks = [lines('a', 4), lines('b', 3, 0, { keepLines: true }), lines('c', 4)];
		expect(band(blocks)).toEqual([
			[0, 7, 20],
			[0, 4, 20],
		]);
		// K2b: the same with the band's own 400 px bottom margin on the shared page.
		expect(band(blocks, 400)).toEqual([
			[0, 7, 20],
			[0, 4, 20],
		]);
	});
	it('grows by steps of the shortest line with lines of mixed heights', () => {
		// K3 [3 of 12 pt][5 of 20 pt kept together][4 of 12 pt]: 8 / 4.
		const blocks = [exact('a', 3, 12), exact('b', 5, 20, { keepLines: true }), exact('c', 4, 12)];
		expect(band(blocks).map(([index, count]) => [index, count])).toEqual([
			[0, 8],
			[0, 4],
		]);
	});
});

describe('balancing on a page another section opened (continuous band capacity)', () => {
	it('balances against the opening section bottom, not the band own margin', () => {
		// S1 [35][35]: 700 px columns need the shared page; the band's own margin leaves 580.
		expect(band([lines('a', 35), lines('b', 35)], 400)).toEqual([
			[0, 35, 20],
			[0, 35, 20],
		]);
		// S2 (V2) [7][18 pt before, 4]: 7 / 4, the gap drawn above the second column.
		expect(band([lines('a', 7), lines('b', 4, 390)], 400)).toEqual([
			[0, 7, 20],
			[0, 4, 46],
		]);
	});
	it('takes the full height when the last whole step leaves the content no room', () => {
		// H0 [24][10 pt before, 24][48]: the first column needs 970 px, more than the 48 whole steps
		// (960 px) of the 975 px column and less than all of it: 48 / 48 on the shared page.
		const blocks = [lines('a', 24), lines('b', 24, 150), lines('c', 48)];
		expect(band(blocks)).toEqual([
			[0, 48, 20],
			[0, 48, 20],
		]);
		// H1: the same with the band's own 400 px bottom margin.
		expect(band(blocks, 400)).toEqual([
			[0, 48, 20],
			[0, 48, 20],
		]);
	});
});

describe('balanceColumns by whole steps', () => {
	// A trial fits once its capacity reaches `needs`; each trial adds one page.
	function search(needs: number) {
		const heights: number[] = [];
		const result = balanceColumns(
			[],
			0,
			100,
			(pages, heightPx) => {
				heights.push(heightPx);
				pages.push({} as LayoutPageBox);
				return { balanceValid: heightPx >= needs };
			},
			undefined,
			30,
		);
		return { heightPx: result.heightPx, valid: result.flow.balanceValid, heights };
	}
	it('returns the fewest whole steps that fit', () => {
		expect(search(50)).toMatchObject({ heightPx: 60 + 1e-3, valid: true });
	});
	it('returns the full height when the top whole step does not fit but the full height does', () => {
		// 3 steps (90 px) of a 100 px column do not fit: the search never narrows from them.
		expect(search(95)).toEqual({ heightPx: 100, valid: true, heights: [90 + 1e-3, 100] });
	});
	it('returns the failing full-height attempt when nothing fits', () => {
		expect(search(120)).toEqual({ heightPx: 100, valid: false, heights: [90 + 1e-3, 100] });
	});
});
