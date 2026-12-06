import { describe, expect, it } from 'vitest';
import type { ChartAxis } from '../model';
import { categoryLabeller } from './chart-category-labels';

const catAxis = (formatCode: string, sourceLinked = false) =>
	({ kind: 'cat', numberFormat: { formatCode, sourceLinked } }) as unknown as ChartAxis;

describe('categoryLabeller', () => {
	it('formats month serials with the axis date code', () => {
		const label = categoryLabeller({ axes: [catAxis('mmm')] });
		expect([45658, 45689, 45717].map(label)).toEqual(['Jan', 'Feb', 'Mar']);
	});

	it('formats numbers with a number code and keeps text categories', () => {
		const label = categoryLabeller({ axes: [catAxis('0.0')] });
		expect(label(2)).toBe('2.0');
		expect(label('Store')).toBe('Store');
	});

	it('keeps the cached text when the format is linked to the source or General', () => {
		expect(categoryLabeller({ axes: [catAxis('mmm', true)] })(45658)).toBe('45658');
		expect(categoryLabeller({ axes: [catAxis('General')] })(45658)).toBe('45658');
		expect(categoryLabeller({})(45658)).toBe('45658');
	});
});
