import { describe, expect, it, vi } from 'vitest';
import { MODULE_LOAD_MESSAGE, loadModule } from './load-module';
import { editErrorMessage } from './ui/edit-error';

const failure = (file: string) =>
	new TypeError(`Failed to fetch dynamically imported module: https://host.test/a/${file}`);

describe('loading code on demand', () => {
	it('fetches the file again, and again after that failed too', async () => {
		const load = (): Promise<{ value: number }> => Promise.reject(failure('one.js?v=2'));
		const again = vi
			.fn<(url: string) => Promise<unknown>>()
			.mockRejectedValueOnce(failure('one.js'))
			.mockResolvedValueOnce({ value: 1 });
		await expect(loadModule(load, 'value', again)).rejects.toMatchObject({
			code: 'MODULE_LOAD_FAILED',
			message: MODULE_LOAD_MESSAGE,
		});
		await expect(loadModule(load, 'value', again)).resolves.toEqual({ value: 1 });
		// What came then is kept: the module must not be there twice.
		await expect(loadModule(load, 'value', again)).resolves.toEqual({ value: 1 });
		expect(again).toHaveBeenCalledTimes(2);
		const [first, second] = again.mock.calls.map(([url]) => new URL(url));
		expect(first!.pathname).toBe('/a/one.js');
		expect(first!.searchParams.get('v')).toBe('2');
		expect(first!.href).not.toBe(second!.href);
	});

	it('does not take a file that names the export otherwise', async () => {
		const load = (): Promise<{ value: number }> => Promise.reject(failure('three.js'));
		await expect(loadModule(load, 'value', () => Promise.resolve({ t: 1 }))).rejects.toThrow(
			MODULE_LOAD_MESSAGE,
		);
	});

	it('says it plainly where the browser names no file', async () => {
		const load = (): Promise<{ value: number }> =>
			Promise.reject(new TypeError('Importing a module script failed.'));
		await expect(loadModule(load, 'value')).rejects.toThrow(MODULE_LOAD_MESSAGE);
		// Also for a load that did not go through here.
		expect(editErrorMessage(failure('two.js'))).toBe(MODULE_LOAD_MESSAGE);
	});

	it('leaves an error of the loaded code alone', async () => {
		await expect(
			loadModule((): Promise<{ value: number }> => Promise.reject(new Error('bad')), 'value'),
		).rejects.toThrow('bad');
	});
});
