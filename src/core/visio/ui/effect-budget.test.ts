import { describe, expect, it } from 'vitest';
import {
	admitEffect,
	effectArea,
	readVisioTransform,
	visioBoxPath,
	type EffectBudget,
} from './index';

const budget = (shade = 0): EffectBudget => ({
	page: [10, 10],
	warnings: new Set(),
	nodes: 0,
	copied: 0,
	castCost: 0,
	area: 0,
	shade,
	cut: 0,
});

describe('what the effects of a page may cost', () => {
	it('counts what lies on the page only', () => {
		const inside = effectArea(budget(), [0, 0, 10, 10], 0);
		expect(effectArea(budget(), [-50, -50, 60, 60], 0)).toBe(inside);
		expect(effectArea(budget(), [20, 20, 30, 30], 0)).toBeLessThan(inside / 10);
	});
	it('leaves half of it whatever the shadows take', () => {
		const full = budget(1e6);
		expect(admitEffect(full, { area: 9_999 })).toBe(true);
		expect(admitEffect(full, { area: 2 })).toBe(false);
		expect(full.warnings.size).toBe(1);
		expect(admitEffect(budget(), { area: 19_999 })).toBe(true);
	});
});

it('reads the transforms the renderer writes', () => {
	expect(readVisioTransform('translate(1 2) scale(2 -2)')).toEqual([2, 0, 0, -2, 1, 2]);
	expect(readVisioTransform('matrix(1 2 3 4 5 6)')).toEqual([1, 2, 3, 4, 5, 6]);
	expect(readVisioTransform(null)).toEqual([1, 0, 0, 1, 0, 0]);
	expect(visioBoxPath([0, 1, 2, 3])).toBe('M 0 1 H 2 V 3 H 0 Z');
});
