import { describe, expect, it } from 'vitest';
import { Deadline, type VbaTimers } from './deadline';

/** Timers on a clock the test moves. */
function clock() {
	let now = 0;
	const due = new Map<number, { at: number; callback: () => void }>();
	let next = 1;
	const timers: VbaTimers = {
		now: () => now,
		setTimeout(callback, ms) {
			due.set(next, { at: now + ms, callback });
			return next++;
		},
		clearTimeout: (handle) => void due.delete(handle as number),
	};
	const advance = (ms: number) => {
		now += ms;
		for (const [handle, timer] of [...due])
			if (timer.at <= now) {
				due.delete(handle);
				timer.callback();
			}
	};
	return { timers, advance };
}

describe('Deadline', () => {
	it('fires once the counted time passes', () => {
		const { timers, advance } = clock();
		const fired: string[] = [];
		const deadline = new Deadline(timers, (reason) => fired.push(reason));
		deadline.start(100, 'late');
		advance(99);
		expect(fired).toEqual([]);
		advance(1);
		expect(fired).toEqual(['late']);
	});

	it('does not count time while the user is asked', () => {
		const { timers, advance } = clock();
		const fired: string[] = [];
		const deadline = new Deadline(timers, (reason) => fired.push(reason));
		deadline.start(100, 'late');
		advance(60);
		const first = deadline.pause();
		const second = deadline.pause();
		advance(10_000);
		first();
		first();
		advance(10_000);
		expect(fired).toEqual([]);
		second();
		advance(39);
		expect(fired).toEqual([]);
		advance(1);
		expect(fired).toEqual(['late']);
	});

	it('ignores the end of a pause from before a reset', () => {
		const { timers, advance } = clock();
		const fired: string[] = [];
		const deadline = new Deadline(timers, (reason) => fired.push(reason));
		deadline.start(100, 'first');
		const stale = deadline.pause();
		deadline.reset();
		deadline.start(100, 'second');
		const current = deadline.pause();
		stale();
		advance(1000);
		expect(fired).toEqual([]);
		current();
		advance(100);
		expect(fired).toEqual(['second']);
	});
});
