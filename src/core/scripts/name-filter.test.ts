import { describe, expect, it } from 'vitest';
import { nameFilter } from './name-filter';

describe('nameFilter', () => {
	it('takes every name when none was asked for', () => {
		expect(['a.xlsx', ''].every(nameFilter())).toBe(true);
	});

	it('takes the names that hold one of the texts, read as they stand', () => {
		const names = ['pivot-a.xlsx', 'slicer.xlsx', 'chart(1).xlsx', 'chart1.xlsx'];
		expect(names.filter(nameFilter('pivot|slicer'))).toEqual(['pivot-a.xlsx', 'slicer.xlsx']);
		expect(names.filter(nameFilter('chart(1)'))).toEqual(['chart(1).xlsx']);
		expect(names.filter(nameFilter('.*'))).toEqual([]);
	});
});
