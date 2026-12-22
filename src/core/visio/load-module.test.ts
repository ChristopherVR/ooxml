import { describe, expect, it, vi } from 'vitest';
import { MODULE_LOAD_MESSAGE, loadModule } from './load-module';
import { editErrorMessage } from './ui/edit-error';

const failure = () =>
	new TypeError('Failed to fetch dynamically imported module: https://host.test/a/one.js');

describe('loading code on demand', () => {
	it('says plainly that a load failed, and loads on the next call', async () => {
		const load = vi
			.fn<() => Promise<{ value: number }>>()
			.mockRejectedValueOnce(failure())
			.mockRejectedValueOnce(new TypeError('Importing a module script failed.'))
			.mockResolvedValueOnce({ value: 1 });
		for (let n = 0; n < 2; n++)
			await expect(loadModule(load)).rejects.toMatchObject({
				code: 'MODULE_LOAD_FAILED',
				message: MODULE_LOAD_MESSAGE,
			});
		await expect(loadModule(load)).resolves.toEqual({ value: 1 });
	});

	it('says it for a load that did not go through here', () => {
		expect(editErrorMessage(failure())).toBe(MODULE_LOAD_MESSAGE);
	});

	it('leaves an error of the loaded code alone', async () => {
		await expect(loadModule(() => Promise.reject(new Error('bad')))).rejects.toThrow('bad');
	});
});
