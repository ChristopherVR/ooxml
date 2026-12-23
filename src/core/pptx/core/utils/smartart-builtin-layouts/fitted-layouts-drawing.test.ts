/** Built-in layouts the engine used to draw past the frame, squeezed or without their words. */
import { describe, expect, it } from 'vitest';

import type { PptxSmartArtDrawingShape } from '../../types';
import { relayoutSmartArt } from '../smartart-relayout';
import { listBuiltinSmartArtLayouts } from './index';
import { textSmartArtData } from './text-layout';

const FRAME = { width: 640, height: 360 };
const WORDS = ['One', 'Two', 'Three'];

function labels(title: string): PptxSmartArtDrawingShape[] {
	const { id } = listBuiltinSmartArtLayouts().find((entry) => entry.title === title)!;
	const data = textSmartArtData(
		WORDS.map((text) => ({ text, level: 0 })),
		id,
		'x',
	)!;
	return (relayoutSmartArt(data, FRAME.width, FRAME.height) ?? []).filter((shape) =>
		shape.text?.trim(),
	);
}

describe('built-in layouts inside their frame', () => {
	it.each(['Accent Process', 'Continuous Arrow Process', 'Horizontal Action List', 'Stacked List'])(
		'%s shows every item at a readable size',
		(title) => {
			const shapes = labels(title);
			const shown = shapes.map(({ text }) => text).join('\n');
			for (const word of WORDS) expect(shown).toContain(word);
			for (const { x, y, width, height } of shapes) {
				expect(width).toBeGreaterThan(12);
				expect(height).toBeGreaterThan(8);
				expect(x).toBeGreaterThan(-3);
				expect(y).toBeGreaterThan(-3);
				expect(x + width).toBeLessThan(FRAME.width + 3);
				expect(y + height).toBeLessThan(FRAME.height + 3);
			}
		},
	);

	it('keeps the titles of Horizontal Action List at their bound, 0.3 of their width', () => {
		const titles = labels('Horizontal Action List');
		expect(titles).toHaveLength(WORDS.length);
		for (const { width, height } of titles) expect(height / width).toBeCloseTo(0.3, 2);
	});
});
