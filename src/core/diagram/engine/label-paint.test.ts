import { describe, expect, it } from 'vitest';

import { labelPaint } from './label-paint';

describe('fill of a style label', () => {
	it('leaves the item roles to the palette', () => {
		expect(labelPaint('node1', '#4472C4')).toEqual({});
		expect(labelPaint(undefined, '#4472C4')).toEqual({});
	});

	it('leaves text roles unfilled, and lines with their outline only', () => {
		expect(labelPaint('revTx', '#4472C4')).toEqual({ fill: 'none' });
		expect(labelPaint('parChTrans1D2', '#4472C4')).toMatchObject({
			fill: 'none',
			stroke: '#4472C4',
		});
	});

	it('gives panels a see-through light fill, an accent outline and dark words', () => {
		expect(labelPaint('fgAcc1', '#4472C4')).toEqual({
			fill: '#FFFFFF',
			fillOpacity: 0.9,
			stroke: '#4472C4',
			strokeWidth: 1,
			fontColor: '#000000',
		});
	});

	it('halves the opacity of a Venn circle and tints a backdrop', () => {
		expect(labelPaint('vennNode1', '#4472C4')).toMatchObject({ fill: '#4472C4', fillOpacity: 0.5 });
		expect(labelPaint('bgShp', '#000000').fill?.toLowerCase()).toBe('#999999');
	});
});
