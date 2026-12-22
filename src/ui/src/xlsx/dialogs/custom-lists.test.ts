// @vitest-environment jsdom
import { createEditSession, createWorkbook } from 'ooxml-core/xlsx';
import type { CustomListsProvider } from 'ooxml-core/xlsx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createTestContext } from '../commands/test-support';
import { provideCustomization, resolveExcelCustomization } from '../customization';
import {
	clearUserSortLists,
	deleteUserSortList,
	importSortListFromRange,
	MAX_CUSTOM_LISTS,
	saveUserSortList,
	updateUserSortList,
	userSortLists,
} from './custom-lists';

afterEach(() => {
	clearUserSortLists();
	vi.restoreAllMocks();
});

function setup(customLists: CustomListsProvider) {
	const ctx = createTestContext(createWorkbook());
	provideCustomization(ctx, () => resolveExcelCustomization({ customLists }));
	return ctx;
}

describe('custom lists kept by the host', () => {
	it('reads and saves through the host and leaves localStorage alone', () => {
		saveUserSortList(['local', 'only']);
		const stored = localStorage.getItem('ooxml.xlsx.customLists');
		const save = vi.fn();
		const lists = [['High', 'Low']];
		const ctx = setup({ lists, save });
		expect(userSortLists(ctx)).toEqual([['High', 'Low']]);
		expect(saveUserSortList(['A', ' B '], ctx)).toBe(1);
		expect(save).toHaveBeenLastCalledWith([
			['High', 'Low'],
			['A', 'B'],
		]);
		expect(updateUserSortList(0, ['Low', 'High'], ctx)).toBe(true);
		expect(deleteUserSortList(1, ctx)).toBe(true);
		expect(save).toHaveBeenLastCalledWith([['Low', 'High']]);
		// The host's own arrays are never changed.
		expect(lists).toEqual([['High', 'Low']]);
		expect(localStorage.getItem('ooxml.xlsx.customLists')).toBe(stored);
		expect(userSortLists()).toEqual([['local', 'only']]);
	});

	it('takes the lists of a new provider and ignores malformed ones', () => {
		const first = { lists: [['a']] };
		expect(userSortLists(setup(first))).toEqual([['a']]);
		const broken = { lists: [[], [1], 'x', ['ok']] } as unknown as CustomListsProvider;
		expect(userSortLists(setup(broken))).toEqual([['ok']]);
	});

	it('keeps an edit when the host recreates its provider with the old lists', () => {
		const ctx = createTestContext(createWorkbook());
		let lists = [['a', 'b']];
		provideCustomization(ctx, () => resolveExcelCustomization({ customLists: { lists } }));
		saveUserSortList(['c', 'd'], ctx);
		lists = [['a', 'b']];
		expect(userSortLists(ctx)).toHaveLength(2);
		lists = [['z', 'y']];
		expect(userSortLists(ctx)).toEqual([['z', 'y']]);
	});

	it('bounds the lists of a host, of the browser and of a typed list', () => {
		const long = Array.from({ length: 2000 }, () => 'abcde');
		const many = Array.from({ length: 400 }, (_, i) => [`a${i}`, 'b']);
		const ctx = setup({ lists: [long, ...many] });
		expect(userSortLists(ctx)).toHaveLength(MAX_CUSTOM_LISTS);
		expect(saveUserSortList(long, ctx)).toBe(-1);
		expect(updateUserSortList(0, long, ctx)).toBe(false);
		localStorage.setItem('ooxml.xlsx.customLists', JSON.stringify([long, ['ok']]));
		expect(userSortLists()).toEqual([['ok']]);
		const full = setup({ lists: many });
		expect(saveUserSortList(['one', 'more'], full)).toBe(-1);
	});

	it('hands back the entries it cannot use, untouched and in their place', () => {
		const long = Array.from({ length: 2000 }, () => ' abcde ');
		const save = vi.fn();
		const ctx = setup({ lists: [['a', 'b'], long, ['c', 'd']], save });
		expect(userSortLists(ctx)).toEqual([
			['a', 'b'],
			['c', 'd'],
		]);
		updateUserSortList(1, ['e', 'f'], ctx);
		expect(save).toHaveBeenLastCalledWith([['a', 'b'], long, ['e', 'f']]);
		saveUserSortList(['g', 'h'], ctx);
		deleteUserSortList(0, ctx);
		expect(save).toHaveBeenLastCalledWith([long, ['e', 'f'], ['g', 'h']]);
		localStorage.setItem('ooxml.xlsx.customLists', JSON.stringify([long, ['ok', 'no']]));
		deleteUserSortList(0);
		expect(JSON.parse(localStorage.getItem('ooxml.xlsx.customLists')!)).toEqual([long]);
	});

	it('imports from a whole-sheet range by its cells, not its addresses', () => {
		const workbook = createWorkbook();
		const edit = createEditSession(workbook);
		edit.setCellValue(0, 900_000, 5, 'last');
		edit.setCellValue(0, 2, 7, 'b');
		edit.setCellValue(0, 2, 1, 'a');
		const sheet = workbook.sheets[0]!;
		const range = { start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } };
		expect(importSortListFromRange(sheet, range)).toEqual(['a', 'b', 'last']);
	});

	it('keeps a change for the session and says so when the host cannot save it', async () => {
		for (const save of [
			() => Promise.reject(new Error('offline')),
			() => {
				throw new Error('refused');
			},
		]) {
			const ctx = setup({ lists: [], save });
			const toast = vi.spyOn(ctx, 'toast');
			saveUserSortList(['x', 'y'], ctx);
			await Promise.resolve();
			await Promise.resolve();
			expect(toast).toHaveBeenCalledWith(
				'Your custom lists could not be saved. They last for this session.',
				'warning',
			);
			expect(userSortLists(ctx)).toEqual([['x', 'y']]);
		}
	});
});
