import { describe, expect, it } from 'vitest';

import type { RenderedRectNode } from '../layout/smartart-layout-types';
import { inDrawingOrder } from './drawing-order';
import { presetAdjustments } from './shape-adjust';

const node = (key: string, offset = 0) => ({ rendered: { key } as RenderedRectNode, offset });

describe('inDrawingOrder', () => {
	it('moves a shape behind as many shapes as its offset says', () => {
		const drawn = inDrawingOrder([node('a'), node('b'), node('arrow', -2), node('c')]);
		expect(drawn.map(({ key }) => key)).toEqual(['arrow', 'a', 'b', 'c']);
	});
});

describe('presetAdjustments', () => {
	it('reads the first angle of a pie, whose default is 0, in degrees', () => {
		expect(presetAdjustments('pie', { 1: 270, 2: 30 })).toEqual({
			adj1: 270 * 60000,
			adj2: 30 * 60000,
		});
	});
	it('keeps the defaults of the handles a definition leaves alone', () => {
		expect(presetAdjustments('swooshArrow', { 2: 0.25 })).toMatchObject({
			adj1: 25000,
			adj2: 25000,
		});
	});
});
