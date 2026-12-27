import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { drawing, FakeWorker, requests, stubFiltering } from './picture-filter.fixtures';

beforeEach(() => {
	stubFiltering();
	// Whether a worker can start is found out once for all pages.
	vi.resetModules();
});
afterEach(() => {
	vi.unstubAllGlobals();
	vi.resetModules();
});

const pictures = () =>
	drawing({ blur: 0.1 }, { blur: 0.2 }, { blur: 0.3 }).pages[0]!.shapes.map(({ image }) => image!);

it('gives up at the first worker that cannot start', async () => {
	const { filterHold, takeFiltered } = await import('./picture-filter-store');
	const hold = filterHold();
	const works = pictures().map((image) => takeFiltered(image, hold)!);
	FakeWorker.all[0]!.onerror!(new Event('error'));
	expect(await Promise.all(works.map((work) => work.done))).toEqual([
		undefined,
		undefined,
		undefined,
	]);
	expect(FakeWorker.all).toHaveLength(1);
	expect(FakeWorker.all[0]!.terminated).toBe(true);
	expect(takeFiltered({ ...pictures()[0]!, blur: 0.4 }, filterHold())).toBeUndefined();
	expect(FakeWorker.all).toHaveLength(1);
});

it('gives up where a worker may not be made', async () => {
	const made = vi.fn(() => {
		throw new Error('Refused by the page.');
	});
	vi.stubGlobal('Worker', made);
	const { filterHold, takeFiltered } = await import('./picture-filter-store');
	const hold = filterHold();
	const [first, second] = pictures().map((image) => takeFiltered(image, hold));
	expect(await first!.done).toBeUndefined();
	expect(second).toBeUndefined();
	expect(made).toHaveBeenCalledOnce();
});

it('goes on with the next picture when a worker that had answered fails', async () => {
	const { filterHold, takeFiltered } = await import('./picture-filter-store');
	const hold = filterHold();
	for (const image of pictures()) takeFiltered(image, hold);
	FakeWorker.all[0]!.answer();
	FakeWorker.all[0]!.onerror!(new Event('error'));
	expect(FakeWorker.all).toHaveLength(2);
	expect(requests()).toHaveLength(3);
});
