import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutFloat, LayoutParagraph } from './input';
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
// R-polygone-pas (Word 16): a column-wide wrapTight picture at the top of its paragraph whose
// polygon covers its full width down to `bottom` (of 21600).
const picture = (bottom: number): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 600,
	heightPx: 200,
	relativeFromH: 'column',
	offsetXPx: 0,
	relativeFromV: 'paragraph',
	offsetYPx: 0,
	wrap: 'tight',
	wrapText: 'bothSides',
	wrapPolygon: {
		vertices: [
			{ x: 0, y: 0 },
			{ x: 0, y: bottom / 21600 },
			{ x: 1, y: bottom / 21600 },
			{ x: 1, y: 0 },
		],
		leftPx: 12,
		rightPx: 12,
	},
});
const anchor = (float: LayoutFloat): LayoutParagraph => ({
	kind: 'paragraph',
	id: 'anchor',
	runs: [{ text: 'x' }],
	floats: [float],
});

describe('a line under a tight wrap contour', () => {
	it.each([
		[10800, 100],
		[11880, 120],
		[21000, 200],
		[21438, 200],
		[21600, 200],
	])(
		'starts on the first line-height step at or below a contour ending at %d',
		(bottom, expected) => {
			const result = layoutDocument(
				{ sections: [{ page, blocks: [anchor(picture(bottom))] }] },
				measurer,
			);
			const block = result.pages[0]!.columns[0]!.blocks[0]!;
			if (block.kind !== 'paragraph') throw new Error('Expected the paragraph');
			// Word steps the blocked line down by its height: 21438 ends at 198.5 px, so the line
			// lands at 200, past neither the contour nor, here, the box.
			expect(block.yPx + (block.lines[0]?.yPx ?? 0)).toBeCloseTo(expected, 3);
		},
	);
});
