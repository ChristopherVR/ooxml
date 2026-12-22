import { expect, it, vi } from 'vitest';
import { lazyModule } from './lazy-module';

it('loads a module once and then uses it at once', async () => {
	const load = vi.fn(async () => ({ value: 1 }));
	const withModule = lazyModule(load);
	const seen: number[] = [];
	await withModule(({ value }) => seen.push(value));
	void withModule(({ value }) => seen.push(value + 1));
	expect(seen).toEqual([1, 2]);
	expect(load).toHaveBeenCalledTimes(1);
});

it('drops the use when loading fails and tries again with the next one', async () => {
	const load = vi
		.fn<() => Promise<string>>()
		.mockRejectedValueOnce(new Error('offline'))
		.mockResolvedValue('ready');
	const withModule = lazyModule(load);
	const use = vi.fn();
	await withModule(use);
	expect(use).not.toHaveBeenCalled();
	await withModule(use);
	expect(use).toHaveBeenCalledWith('ready');
});
