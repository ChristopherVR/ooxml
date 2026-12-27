import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { resolveShowForward } from './presentation-show-step';
import {
	showAutoAdvanceLabelKey,
	showAutoAdvanceState,
	ShowAutoAdvanceTimer,
	toggleShowAutoAdvance,
} from './show-auto-advance';

const slide = (advanceAfterMs?: number): PptxSlide =>
	({ id: 's', elements: [], transition: { type: 'none', advanceAfterMs } }) as unknown as PptxSlide;

const timed = { slide: slide(3000), useTimings: true, endOfShow: false, paused: false };

describe('the Pause / Resume command of a timed show', () => {
	it('is offered only on a slide that advances by itself', () => {
		expect(showAutoAdvanceState(timed)).toBe('running');
		expect(showAutoAdvanceState({ ...timed, paused: true })).toBe('paused');
		expect(showAutoAdvanceState({ ...timed, useTimings: undefined })).toBe('running');
		expect(showAutoAdvanceState({ ...timed, slide: slide() })).toBeUndefined();
		expect(showAutoAdvanceState({ ...timed, slide: undefined })).toBeUndefined();
		expect(showAutoAdvanceState({ ...timed, useTimings: false })).toBeUndefined();
		expect(showAutoAdvanceState({ ...timed, endOfShow: true })).toBeUndefined();
	});

	it('pauses only a timed slide but always resumes', () => {
		expect(toggleShowAutoAdvance(timed)).toBeTruthy();
		expect(toggleShowAutoAdvance({ ...timed, slide: slide() })).toBeFalsy();
		expect(toggleShowAutoAdvance({ ...timed, paused: true })).toBeFalsy();
		expect(toggleShowAutoAdvance({ ...timed, slide: slide(), paused: true })).toBeFalsy();
	});

	it('is named for what it does next', () => {
		expect(showAutoAdvanceLabelKey('running')).toBe('pptx.rehearse.pause');
		expect(showAutoAdvanceLabelKey('paused')).toBe('pptx.rehearse.resume');
	});
});

describe('the clock of a timed show', () => {
	beforeEach(() => {
		vi.useFakeTimers();
	});
	afterEach(() => {
		vi.useRealTimers();
	});

	const start = (delayMs: number | undefined) => {
		const advance = vi.fn();
		const timer = new ShowAutoAdvanceTimer(advance);
		timer.schedule(delayMs);
		return { advance, timer };
	};

	it('ticks once, and a new slide replaces the pending tick', () => {
		const { advance, timer } = start(1000);
		timer.schedule(500);
		vi.advanceTimersByTime(5000);
		expect(advance).toHaveBeenCalledOnce();
		timer.schedule(1000);
		timer.schedule(undefined);
		vi.advanceTimersByTime(5000);
		expect(advance).toHaveBeenCalledOnce();
	});

	it('leaves a slide only when its time is over, though somebody clicked through its effects', () => {
		const steps: string[] = [];
		let builds = 1;
		const timer = new ShowAutoAdvanceTimer(() => {
			const { kind } = resolveShowForward({
				currentIndex: 0,
				currentSlide: slide(3000),
				showOrder: [0, 1],
				endOfShow: false,
				loop: false,
				endWithBlackSlide: true,
				advanceBuild: () => builds-- > 0,
			});
			steps.push(`${kind} ${Date.now()}`);
			if (kind === 'stay') timer.goOn(() => 1000);
			return undefined;
		});
		vi.setSystemTime(0);
		timer.schedule(1000);
		vi.advanceTimersByTime(60_000);
		expect(steps).toStrictEqual(['stay 1000', 'stay 2000', 'go 3000']);
	});

	it('does not ask again at once on a slide that has no time and nowhere to go', () => {
		const advance = vi.fn(() => timer.goOn(() => 0));
		const timer: ShowAutoAdvanceTimer = new ShowAutoAdvanceTimer(advance);
		timer.schedule(0);
		vi.advanceTimersByTime(500);
		expect(advance).toHaveBeenCalledTimes(11);
	});

	it('resumes with the time that was left', () => {
		const { advance, timer } = start(1000);
		vi.advanceTimersByTime(700);
		timer.setPaused(true);
		vi.advanceTimersByTime(60_000);
		expect(advance).not.toHaveBeenCalled();
		timer.setPaused(false);
		vi.advanceTimersByTime(299);
		expect(advance).not.toHaveBeenCalled();
		vi.advanceTimersByTime(1);
		expect(advance).toHaveBeenCalledOnce();
	});

	it('holds a slide entered while paused, for its whole delay', () => {
		const { advance, timer } = start(1000);
		timer.setPaused(true);
		timer.schedule(2000);
		vi.advanceTimersByTime(60_000);
		timer.setPaused(false);
		vi.advanceTimersByTime(1999);
		expect(advance).not.toHaveBeenCalled();
		vi.advanceTimersByTime(1);
		expect(advance).toHaveBeenCalledOnce();
	});

	it('resumes to nothing on a slide that waits for input', () => {
		const { advance, timer } = start(1000);
		timer.setPaused(true);
		timer.schedule(undefined);
		timer.setPaused(false);
		vi.advanceTimersByTime(60_000);
		expect(advance).not.toHaveBeenCalled();
	});

	/** A timed show whose next slide arrives when `arrive` is called. */
	const startWaiting = () => {
		let there = false;
		const steps: string[] = [];
		const timer = new ShowAutoAdvanceTimer(() => {
			steps.push(there ? 'go' : 'wait');
			return there ? undefined : () => there;
		});
		timer.schedule(1000);
		const arrive = () => {
			there = true;
		};
		return { timer, steps, arrive };
	};

	it('goes on by itself when the slide it waits for has arrived, after its delay only once', () => {
		const { steps, arrive } = startWaiting();
		vi.advanceTimersByTime(60_000);
		expect(steps).toStrictEqual(['wait']);
		arrive();
		vi.advanceTimersByTime(250);
		expect(steps).toStrictEqual(['wait', 'go']);
		vi.advanceTimersByTime(60_000);
		expect(steps).toHaveLength(2);
	});

	it('does not go on while paused, hidden, or after the presenter left the slide', () => {
		const paused = startWaiting();
		vi.advanceTimersByTime(1000);
		paused.timer.setPaused(true);
		paused.arrive();
		vi.advanceTimersByTime(60_000);
		expect(paused.steps).toStrictEqual(['wait']);
		paused.timer.setPaused(false);
		vi.advanceTimersByTime(250);
		expect(paused.steps).toStrictEqual(['wait', 'go']);

		const hidden = startWaiting();
		vi.advanceTimersByTime(1000);
		hidden.timer.cancel();
		hidden.arrive();
		vi.advanceTimersByTime(60_000);
		expect(hidden.steps).toStrictEqual(['wait']);
		hidden.timer.rearm(1000);
		vi.advanceTimersByTime(1000);
		expect(hidden.steps).toStrictEqual(['wait', 'go']);

		const left = startWaiting();
		vi.advanceTimersByTime(1000);
		left.timer.schedule(undefined);
		left.arrive();
		vi.advanceTimersByTime(60_000);
		expect(left.steps).toStrictEqual(['wait']);
	});

	it('restarts the delay when a hidden tab returns, but leaves a paused show paused', () => {
		const { advance, timer } = start(1000);
		vi.advanceTimersByTime(900);
		timer.cancel();
		vi.advanceTimersByTime(60_000);
		timer.rearm(1000);
		vi.advanceTimersByTime(999);
		expect(advance).not.toHaveBeenCalled();

		timer.setPaused(true);
		timer.cancel();
		timer.rearm(1000);
		vi.advanceTimersByTime(60_000);
		expect(advance).not.toHaveBeenCalled();
		timer.setPaused(false);
		vi.advanceTimersByTime(1);
		expect(advance).toHaveBeenCalledOnce();
	});
});
