import { describe, expect, it } from 'vitest';
import { floatExclusion, lineBoxesFor, sameExclusions } from './wrap';
import { layoutDocument } from './layout';
import { paragraphFloats } from './adapt-floats';
import type { InlineImage, Paragraph } from '../index';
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

describe('the wrap polygon of a turned or flipped drawing', () => {
	// Word 16: the text beside a picture whose polygon is a triangle on its base, 144 by 72 pt.
	const lines = (transform: InlineImage['transform']) => {
		const image: InlineImage = {
			relId: 'rId1',
			partName: 'word/media/a.png',
			contentType: 'image/png',
			widthPx: 192,
			heightPx: 96,
			anchored: true,
			...(transform && { transform }),
			placement: {
				wrap: 'tight',
				wrapText: 'bothSides',
				wrapPolygon: {
					vertices: [
						{ x: 0.5, y: 0 },
						{ x: 0, y: 1 },
						{ x: 1, y: 1 },
					],
					leftPx: 0,
					rightPx: 0,
				},
			},
		};
		const [float] = paragraphFloats({ runs: [{ text: '', image }] } as Paragraph);
		const box = { ...float!, turned: undefined, xPx: 200, yPx: 100, widthPx: 192, heightPx: 96 };
		const at = lineBoxesFor([floatExclusion(box as never)], 0, 0, 800);
		return (top: number) => {
			const hole = at(top, 24).holes?.[0];
			return hole && [Math.round(hole.startPx), Math.round(hole.endPx)];
		};
	};

	it('stands on its base, on its point and on its side with the drawing', () => {
		const upright = lines(undefined);
		expect([upright(100), upright(172)]).toEqual([
			[272, 320],
			[200, 392],
		]);
		// On its point, the first line keeps clear of the whole upper side.
		for (const upsideDown of [lines({ rotation: 180 }), lines({ flipV: true })])
			expect([upsideDown(100), upsideDown(172)]).toEqual([
				[200, 392],
				[272, 320],
			]);
		const side = lines({ rotation: 90 });
		expect([side(52), side(136), side(220)]).toEqual([
			[248, 272],
			[248, 344],
			[248, 272],
		]);
		expect(lines({ flipH: true })(100)).toEqual([272, 320]);
	});
});

describe('one-sided picture wrapping', () => {
	const edge = (wrapText: 'left' | 'right') =>
		floatExclusion({
			xPx: 0,
			yPx: 0,
			widthPx: 200,
			heightPx: 100,
			wrap: 'through',
			wrapText,
			wrapPolygon: {
				vertices: [
					{ x: 0, y: 0 },
					{ x: 0.5, y: 1 },
					{ x: 1, y: 1 },
					{ x: 1, y: 0 },
				],
				leftPx: 0,
				rightPx: 0,
			},
		});

	it('retries along the contour until the requested side has room', () => {
		const line = lineBoxesFor([edge('left')], 0, 0, 600);
		expect(line(0, 20, true, 20).gapBeforePx).toBe(40);
		expect(line(40, 20, true, 20)).toMatchObject({
			gapBeforePx: 0,
			leftInsetPx: 0,
			rightInsetPx: 560,
		});
	});

	it('invalidates a layout pass when only the allowed side changes', () => {
		expect(sameExclusions(new Map([[0, [edge('left')]]]), new Map([[0, [edge('right')]]]))).toBe(
			false,
		);
	});

	it('clears the shorter of two pictures requiring opposite sides', () => {
		const box = { widthPx: 100, heightPx: 100, yPx: 0, wrap: 'square' };
		const line = lineBoxesFor(
			[
				floatExclusion({ ...box, xPx: 120, wrapText: 'left' }),
				floatExclusion({ ...box, xPx: 300, heightPx: 60, wrapText: 'right' }),
			],
			0,
			0,
			600,
		);
		expect(line(0, 20).gapBeforePx).toBe(60);
		expect(line(60, 20)).toMatchObject({ gapBeforePx: 0, leftInsetPx: 0, rightInsetPx: 492 });
	});
});
