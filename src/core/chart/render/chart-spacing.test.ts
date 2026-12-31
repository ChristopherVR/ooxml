import { describe, expect, it } from 'vitest';
import type { ChartViewModel } from './chart-view';
import { barLayout } from './chart-spacing';

const model = (horizontal: boolean, reverseOrder: boolean) =>
	({
		horizontal,
		series: [{}, {}],
		axes: { category: { range: { reverseOrder } } },
	}) as unknown as ChartViewModel;

describe('barLayout', () => {
	// y grows downwards, so an upward cluster starts with its first series at the bottom.
	it.each([
		['columns', false, false, 'first'],
		['columns with reversed categories', false, true, 'last'],
		['bars', true, false, 'last'],
		['bars with reversed categories', true, true, 'first'],
	] as const)('orders the series of %s', (_, horizontal, reversed, first) => {
		const { offset } = barLayout(model(horizontal, reversed), 100);
		expect(offset(0) < offset(1)).toBe(first === 'first');
	});
});
