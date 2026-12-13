import { describe, expect, it } from 'vitest';

import type { ChartSvgGradientDef } from './gradient-definition';
import { chartGradientMarkup } from './gradient-markup';

describe('chartGradientMarkup', () => {
	it('writes a linear gradient with its stops', () => {
		const markup = chartGradientMarkup({
			kind: 'linearGradient',
			id: 'g',
			x1: 0,
			y1: 0,
			x2: 1,
			y2: 0.5,
			stops: [
				{ offset: 0, color: '#FF0000' },
				{ offset: 1, color: '#0000FF', opacity: 0.5 },
			],
		} as ChartSvgGradientDef);
		expect(markup).toBe(
			'<linearGradient id="g" x1="0" y1="0" x2="1" y2="0.5"><stop offset="0" stop-color="#FF0000" stop-opacity="1"/><stop offset="1" stop-color="#0000FF" stop-opacity="0.5"/></linearGradient>',
		);
	});

	it('writes numeric fields as numbers even when a string reached them', () => {
		const hostile = '1"/><script>alert(1)</script><x a="' as unknown as number;
		const markup = chartGradientMarkup({
			kind: 'radialGradient',
			id: 'r',
			cx: hostile,
			cy: 0.5,
			r: 0.5,
			stops: [{ offset: hostile, color: '#000', opacity: hostile }],
		} as ChartSvgGradientDef);
		expect(markup).not.toContain('<script');
		expect(markup).toContain('cx="0" cy="0.5" r="0.5"');
		expect(markup).toContain('offset="0" stop-color="#000" stop-opacity="1"');
	});
});
