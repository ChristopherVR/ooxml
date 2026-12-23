import { describe, expect, it } from 'vitest';

import type { PptxElement, PptxSmartArtNode } from '../types';
import { tagSmartArtElementTextFrame } from './smartart-element-style-label';
import { readableItems } from './smartart-readable-items';

const FRAME = { x: 100, y: 50, width: 640, height: 360 };
const nodes = (...texts: string[]): PptxSmartArtNode[] =>
	texts.map((text, index) => ({ id: `n${index}`, text }));

type Box = { x: number; y: number; width: number; height: number; rotation?: number };

function label(text: string, box: Box, frame?: Box): PptxElement {
	const element = { type: 'shape', id: text, shapeType: 'rect', text, ...box } as PptxElement;
	if (frame) tagSmartArtElementTextFrame(element, frame);
	return element;
}

describe('the items a reader misses', () => {
	it('keeps a side label turned by a quarter at the edge of the diagram', () => {
		// 300 by 40 pixels, read upwards: it covers 100..140 by 80..380, inside the frame.
		const side = { x: -30, y: 210, width: 300, height: 40, rotation: 270 };
		expect(readableItems([label('Side', side, side)], nodes('Side'), FRAME)).toEqual({
			labels: 1,
			lost: 0,
		});
	});

	it('loses a label whose turn takes it out of the diagram', () => {
		const wide = { x: 110, y: 60, width: 400, height: 40, rotation: 90 };
		expect(readableItems([label('Out', wide, wide)], nodes('Out'), FRAME).lost).toBe(1);
	});

	it('compares turned labels where they stand', () => {
		// The same rectangle, one upright and one turned: they only cross in the middle.
		const box = { x: 270, y: 210, width: 300, height: 40 };
		const upright = label('Across', box, box);
		const turned = label('Up', { ...box, rotation: 270 }, { ...box, rotation: 270 });
		expect(readableItems([upright, turned], nodes('Across', 'Up'), FRAME).lost).toBe(0);
		// Side by side unturned, on top of each other once turned.
		const first = { x: 200, y: 210, width: 200, height: 40, rotation: 270 };
		const second = { x: 280, y: 130, width: 40, height: 200 };
		expect(
			readableItems(
				[label('One', first, first), label('Two', second, second)],
				nodes('One', 'Two'),
				FRAME,
			).lost,
		).toBe(1);
	});

	it('measures a sliver along the words, not along the canvas', () => {
		const thin = { x: 300, y: 200, width: 100, height: 5, rotation: 90 };
		expect(readableItems([label('Thin', thin, thin)], nodes('Thin'), FRAME).lost).toBe(1);
		const narrow = { x: 300, y: 200, width: 40, height: 10, rotation: 90 };
		expect(readableItems([label('Narrow', narrow, narrow)], nodes('Narrow'), FRAME).lost).toBe(0);
	});

	it('takes words without a frame of their own as upright in a turned shape', () => {
		const shape = { x: 110, y: 60, width: 400, height: 40, rotation: 90 };
		expect(readableItems([label('Upright', shape)], nodes('Upright'), FRAME).lost).toBe(0);
	});
});
