import { describe, expect, it } from 'vitest';
import {
	categoryLevelsWithLabel,
	categoryLevelsWithoutRow,
	categoryLevelsWithRow,
	categoryRunStarts,
	currentCategoryLevels,
	parentCacheWithoutRow,
} from './category-levels';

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

describe('the rows of a hierarchy', () => {
	const sparse = [
		['Jan', 'Feb', 'Mar'],
		['Q1', '', 'Q2'],
	];

	it('are renamed, added and removed in every level', () => {
		expect(categoryLevelsWithLabel(sparse, 1, 'X')).toEqual([['Jan', 'X', 'Mar'], sparse[1]]);
		expect(categoryLevelsWithRow(sparse, 3, 'Apr')).toEqual([
			['Jan', 'Feb', 'Mar', 'Apr'],
			['Q1', '', 'Q2', 'Q2'],
		]);
		expect(categoryLevelsWithRow([['Jan'], ['Q1']], 2, 'Mar')).toEqual([
			['Jan', '', 'Mar'],
			['Q1', 'Q1', 'Q1'],
		]);
		expect(categoryLevelsWithoutRow(sparse, 0)).toEqual([
			['Feb', 'Mar'],
			['Q1', 'Q2'],
		]);
		expect(categoryLevelsWithoutRow(sparse, 2)).toEqual([
			['Jan', 'Feb'],
			['Q1', ''],
		]);
	});

	it('pass the name of a parent on when its first row goes', () => {
		const level = {
			type: 'string' as const,
			pointCount: 4,
			points: [
				{ index: 0, value: 'Q1' },
				{ index: 2, value: 'Q2' },
				{ index: 3, value: 'Q3' },
			],
		};
		const names = (slot: number) =>
			parentCacheWithoutRow(level, slot, 4).points.map(({ index, value }) => `${index}${value}`);
		expect(names(0)).toEqual(['0Q1', '1Q2', '2Q3']);
		expect(names(1)).toEqual(['0Q1', '1Q2', '2Q3']);
		expect(names(2)).toEqual(['0Q1', '2Q3']);
		expect(names(3)).toEqual(['0Q1', '2Q2']);
	});
});
