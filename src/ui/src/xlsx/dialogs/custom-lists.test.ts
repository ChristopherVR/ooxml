// @vitest-environment jsdom
import { createWorkbook } from 'ooxml-core/xlsx';
import type { CustomListsProvider } from 'ooxml-core/xlsx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createTestContext } from '../commands/test-support';
import { provideCustomization, resolveExcelCustomization } from '../customization';
import {
	clearUserSortLists,
	deleteUserSortList,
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
