import { afterEach, describe, expect, it, vi } from 'vitest';

import {
	loadSmartArtSave,
	preloadSmartArtSave,
	resetSmartArtSave,
	smartArtSaveSource,
} from './smartart-save-loader';

describe('the code that saves SmartArt', () => {
	afterEach(() => {
		vi.restoreAllMocks();
		resetSmartArtSave();
	});

	it('is fetched once, when a diagram is read', async () => {
		resetSmartArtSave();
		const load = vi.spyOn(smartArtSaveSource, 'load');
		preloadSmartArtSave();
		preloadSmartArtSave();
		const code = await loadSmartArtSave();
		expect(load).toHaveBeenCalledTimes(1);
		expect(code.mergeSmartArtPointXml).toBeTypeOf('function');
		// A save without a network works from here on.
		load.mockRejectedValue(new TypeError('Failed to fetch'));
		expect(await loadSmartArtSave()).toBe(code);
	});

	it('is fetched again after a failure, which only the save reports', async () => {
		resetSmartArtSave();
		const load = vi
			.spyOn(smartArtSaveSource, 'load')
			.mockRejectedValue(new TypeError('Failed to fetch'));
		preloadSmartArtSave();
		await expect(loadSmartArtSave()).rejects.toThrow(/could not be loaded/u);
		load.mockRestore();
		expect((await loadSmartArtSave()).mergeSmartArtPointXml).toBeTypeOf('function');
	});
});
