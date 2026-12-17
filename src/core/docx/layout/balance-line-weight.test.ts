import { describe, expect, it } from 'vitest';
import { twips } from '../index';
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
function split(blocks: LayoutParagraph[]) {
	const sections: LayoutSection[] = [
		{ page, columns: { count: 2, gapPx: 10 }, blocks },
		{ page, break: 'continuous', blocks: [lines('after', 1)] },
	];
	const { pages } = layoutSections({ sections }, measurer);
	const columns = pages[0]!.columns;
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
	it('does not round up a gap of a few twips', () => {
		// 3054: 17 twips before weighs nothing: [5][17 tw before, 5] splits 5 / 5.
		expect(split([lines('a', 5), lines('b', 5, 25)])).toEqual([5, 5]);
	});
});
