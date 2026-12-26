// @vitest-environment jsdom
/** One recording for each visit to a slide, and none in passing that takes an earlier one's place. */
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { FakeRecorder } from './narration.test-support';
import { createSlideRecorder } from './slide-recorder';

let now = 0;
beforeEach(() => {
	now = 0;
	FakeRecorder.made = [];
	vi.spyOn(performance, 'now').mockImplementation(() => now);
	vi.stubGlobal('MediaRecorder', FakeRecorder);
});
afterEach(() => {
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
});

const create = (earlier: string[] = []) =>
	createSlideRecorder({} as MediaStream, window, (id) => earlier.includes(id));

it('records each slide on its own and leaves the breaks out', async () => {
	const recorder = create();
	recorder.show('a');
	expect(FakeRecorder.made).toHaveLength(0);
	recorder.record(true);
	now = 2000;
	recorder.record(false);
	now = 9000;
	expect(recorder.times()).toEqual({ slide: 2000, total: 2000 });
	expect(FakeRecorder.made[0]!.state).toBe('paused');
	recorder.record(true);
	now = 10_000;
	recorder.show('b');
	now = 14_000;
	expect(recorder.times()).toEqual({ slide: 4000, total: 7000 });
	recorder.show(undefined);
	now = 20_000;
	const slides = await recorder.finish();
	expect(slides.map(({ id, shownMs, parts }) => [id, shownMs, parts.length])).toEqual([
		['a', 3000, 1],
		['b', 4000, 1],
	]);
	expect(FakeRecorder.made.every(({ state }) => state === 'inactive')).toBe(true);
});

it('keeps the last visit to a slide, but not one in passing', async () => {
	const recorder = create(['told']);
	recorder.record(true);
	for (const [id, ms] of [
		['a', 5000],
		['b', 200],
		['a', 3000],
		['told', 999],
		['b', 300],
		['a', 400],
	] as const) {
		recorder.show(id);
		now += ms;
	}
	const slides = await recorder.finish();
	expect(slides.map(({ id, shownMs }) => [id, shownMs])).toEqual([
		['a', 3000],
		['b', 200],
	]);
});

it('keeps the time of a slide that no recorder could be started for', async () => {
	vi.stubGlobal(
		'MediaRecorder',
		class {
			constructor() {
				throw new DOMException('No', 'NotSupportedError');
			}
		},
	);
	const recorder = create();
	recorder.show('a');
	recorder.record(true);
	now = 1500;
	expect(await recorder.finish()).toEqual([{ id: 'a', shownMs: 1500, parts: [] }]);
});
