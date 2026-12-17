import { describe, expect, it } from 'vitest';
import { signedTwips, twips } from '../index';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutParagraph, LayoutSection } from './input';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page = {
	widthPx: 400,
	heightPx: 1000,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};
// `lines` forced lines of 20 px, widow control off, `before` twips above. The probes' gaps are
// scaled from their 13.8 pt lines (18 pt = 1.3 lines = 26 px = 390 twips).
const lines = (id: string, count: number, before = 0): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	widowControl: false,
	spacingBeforeTwips: twips(before),
	runs: [{ text: Array.from({ length: count }, (_, i) => `${id}-${i}`).join('\n') }],
});
// As in the probes, the band starts below a one-column paragraph: the gap above its second column
// is then drawn (Word and ooxml drop it in a band at the top of the page).
function split(blocks: LayoutParagraph[]) {
	const sections: LayoutSection[] = [
		{ page, blocks: [lines('before', 1)] },
		{ page, break: 'continuous', columns: { count: 2, gapPx: 10 }, blocks },
		{ page, break: 'continuous', blocks: [lines('after', 1)] },
	];
	const { pages } = layoutSections({ sections }, measurer);
	const columns = pages[0]!.columns.filter((column) => column.sectionIndex === 1);
	const count = (index: number) =>
		columns[index]!.blocks.reduce(
			(sum, block) => sum + (block.kind === 'paragraph' ? block.lines.length : 0),
			0,
		);
	return [count(0), count(1)];
}

describe('balancing a two-column text band (R-equilibre-colonnes-b/-c, Word 16)', () => {
	it('keeps a short paragraph whole in column 1 when the gap after it weighs two lines', () => {
		// V2: [7 lines][18 pt before, 4 lines]: 6 lines would leave 1 line, an 18 pt gap and 4 lines.
		expect(split([lines('a', 7), lines('b', 4, 390)])).toEqual([7, 4]);
	});
	it('counts a small gap in column 1 as one line', () => {
		// V12: [3][6 pt before, 6]: 3 + 1 lines and the gap weigh as much as the 5 lines left.
		expect(split([lines('a', 3), lines('b', 6, 174)])).toEqual([4, 5]);
	});
	it('lets the second column end lower than the first', () => {
		// V11: column 1 ends 9.45 pt above column 2.
		expect(
			split([
				lines('a', 2),
				lines('b', 2),
				lines('c', 1),
				lines('d', 4, 395),
				lines('e', 3),
				lines('f', 4),
			]),
		).toEqual([7, 9]);
	});
	it('counts even a gap of a few twips in column 1 as one line', () => {
		// R-equilibre-colonnes-d D1: [3][10 twips before, 6] splits 3 + 1 / 5 like a 100 twip gap.
		expect(split([lines('a', 3), lines('b', 6, 10)])).toEqual([4, 5]);
	});
	it('does not weigh the gap above the second column', () => {
		expect(split([lines('a', 5), lines('b', 5, 25)])).toEqual([5, 5]);
	});
});

// Lines of `pt` points (exact spacing), `before` twips above.
const exact = (id: string, count: number, pt: number, before = 0): LayoutParagraph => ({
	...lines(id, count, before),
	lineSpacingTwips: signedTwips(Math.round(pt * 20)),
	lineSpacingRule: 'exact',
});
// 3054's band: 15.87, 13.16, 12.07 and 12.01 pt lines; `small` twips before its short paragraphs.
const band3054 = (small: number) => [
	exact('a', 2, 15.87),
	exact('b', 2, 13.16, small),
	exact('c', 1, 13.16, small),
	exact('d', 1, 12.07, small),
	exact('e', 4, 12.01, 363),
	exact('f', 3, 12.01, small && 7),
	exact('g', 4, 12.01, small && 7),
];

describe('balancing lines of different heights (R-equilibre-colonnes-e/-f, Word 16)', () => {
	it('grows 3054 by steps of its shortest line', () => {
		// R1: not 7 / 10 (116.0 and 120.8 pt fit 10.06 steps of 12 pt) but 8 / 9 at 11 steps.
		expect(split(band3054(17))).toEqual([8, 9]);
		// R2: without the 17 and 7 twip gaps, 7 / 10 (113.4 and 120.1 pt) fit 10 steps.
		expect(split(band3054(0))).toEqual([7, 10]);
	});
	it('counts the gap drawn above the second column', () => {
		// G5 [5][18 pt before, 6] of 13.8 pt: 6 steps leave the gap and 6 lines no room.
		expect(split([exact('a', 5, 13.8), exact('b', 6, 13.8, 360)])).toEqual([6, 5]);
		// F9 [4 of 24 pt][3 pt before, 5 of 20]: 5 steps of 20 pt hold 4 lines, not 3 pt and 5.
		expect(split([exact('a', 4, 24), exact('b', 5, 20, 60)])).toEqual([5, 4]);
		// R14 [4 of 13.8][20 pt before, 5 of 12]: 7 steps of 12 pt hold the gap and 5 lines.
		expect(split([exact('a', 4, 13.8), exact('b', 5, 12, 400)])).toEqual([4, 5]);
	});
	it('steps by the shortest line wherever it is', () => {
		// F3 [7 of 20][3 of 16][4 of 13.8]: 10 steps of 13.8 pt hold 6 and 8 lines.
		expect(split([exact('a', 7, 20), exact('b', 3, 16), exact('c', 4, 13.8)])).toEqual([6, 8]);
		// F1 [3 of 12][2 of 24]: 4 steps of 12 pt hold 3 lines and one of 24 pt beside 24 pt.
		expect(split([exact('a', 3, 12), exact('b', 2, 24)])).toEqual([3, 2]);
	});
});
