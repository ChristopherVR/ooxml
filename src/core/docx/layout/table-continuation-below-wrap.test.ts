import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutTable } from './input';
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
// Fifty one-line rows: the table runs onto a second page.
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 600,
	rows: Array.from({ length: 50 }, (_, index) => ({
		cells: [
			{
				paragraphs: [{ kind: 'paragraph' as const, id: `c${index}`, runs: [{ text: 'cell' }] }],
				widthPx: 600,
			},
		],
	})),
};
// A header logo on the right half of every page whose wrap reaches 30 px into the body.
const logo: Exclusion = {
	xPx: 400,
	yPx: 20,
	widthPx: 300,
	heightPx: 110,
	topAndBottom: false,
	bothSides: true,
};

describe('a table continued on a page with a wrapped header picture', () => {
	// 3266 p. 2: Word starts the continued table under the header logo, as it does on page 1.
	it('starts each fragment below the picture', () => {
		const { pages } = layoutDocument(
			{ sections: [{ page, blocks: [table] }], storyWrap: () => () => [logo] },
			measurer,
		);
		expect(pages.length).toBeGreaterThan(1);
		for (const sheet of pages.slice(0, 2)) {
			const fragment = sheet.columns[0]!.blocks.find((block) => block.blockId === 't')!;
			expect(fragment.yPx).toBeCloseTo(30);
		}
	});
});
