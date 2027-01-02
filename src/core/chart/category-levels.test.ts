import { describe, expect, it } from 'vitest';
import { categoryRunStarts, currentCategoryLevels } from './category-levels';

describe('levels that repeat a parent over its run', () => {
	it('starts a run where the label or any level above it changes', () => {
		expect(
			categoryRunStarts([
				['Jan', 'Feb', 'Jan', 'Jan'],
				['Q1', 'Q1', 'Q1', 'Q1'],
				['2025', '2025', '2026', '2026'],
			]),
		).toEqual([
			[true, true, true, false],
			[true, false, true, false],
			[true, false, true, false],
		]);
		expect(categoryRunStarts([])).toEqual([]);
	});

	it('are current only while the leaves are the categories', () => {
		const levels = [
			['Jan', 'Feb'],
			['Q1', 'Q1'],
		];
		expect(currentCategoryLevels(['Jan', 'Feb'], levels)).toBe(levels);
		expect(currentCategoryLevels(['Jan', 'March'], levels)).toBeUndefined();
		expect(currentCategoryLevels(['Jan'], levels)).toBeUndefined();
		expect(currentCategoryLevels(['Jan', 'Feb', 'Mar'], levels)).toBeUndefined();
		expect(currentCategoryLevels(['Jan'], undefined)).toBeUndefined();
	});
});
