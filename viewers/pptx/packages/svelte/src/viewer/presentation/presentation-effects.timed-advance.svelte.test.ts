import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync } from 'svelte';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { PresentationController } from './presentation-controller.svelte';
import { usePresentationEffects } from './presentation-effects.svelte';

/** Only what `usePresentationEffects` reads; no stage root, so no DOM wiring. */
function stubController(advance: () => void): PresentationController {
	return {
		start: vi.fn(),
		stop: vi.fn(),
		onSlideShown: vi.fn(),
		advance,
		elementStates: new Map(),
		interactiveTriggerShapeIds: new Set(),
		hoverTriggerShapeIds: new Set(),
		keyframesCss: '',
		endOfShowVisible: false,
		autoAdvancePaused: false,
	} as unknown as PresentationController;
}

// Issue #141: PowerPoint counts a slide's "After" time from the end of its own
// transition. Arming the timer on entry let a slide set to advance after 0 s
// move on at once, so the next slide's transition replaced its 700 ms fade and
// the slide appeared in a single frame.
describe('usePresentationEffects timed advance', () => {
	let destroy: (() => void) | undefined;

	beforeEach(() => {
		vi.useFakeTimers();
	});

	afterEach(() => {
		destroy?.();
		destroy = undefined;
		vi.useRealTimers();
	});

	it('waits out the entry transition before a 0 s timing advances', () => {
		const advance = vi.fn();
		const slide = {
			id: 's6',
			elements: [],
			transition: { type: 'fade', durationMs: 700, advanceOnClick: false, advanceAfterMs: 0 },
		} as unknown as PptxSlide;
		destroy = $effect.root(() => {
			usePresentationEffects({
				controller: stubController(advance),
				getPresenting: () => true,
				getCurrentIndex: () => 5,
				getActiveSlide: () => slide,
				getStageRoot: () => null,
			});
		});
		flushSync();

		vi.advanceTimersByTime(699);
		expect(advance).not.toHaveBeenCalled();
		vi.advanceTimersByTime(1);
		expect(advance).toHaveBeenCalledOnce();
	});

	it('goes on after each animation build that its time revealed', () => {
		const advance = vi.fn();
		const slide = {
			id: 's3',
			elements: [],
			transition: { type: 'none', advanceAfterMs: 1000 },
		} as unknown as PptxSlide;
		destroy = $effect.root(() => {
			usePresentationEffects({
				controller: stubController(advance),
				getPresenting: () => true,
				getCurrentIndex: () => 2,
				getActiveSlide: () => slide,
				getStageRoot: () => null,
			});
		});
		flushSync();
		vi.advanceTimersByTime(3000);
		expect(advance).toHaveBeenCalledTimes(3);
	});

	it('leaves a slide at its time though its effect was clicked by hand', () => {
		const slides = [
			{
				id: 's1',
				elements: [{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 }],
				nativeAnimations: [
					{
						targetId: 'box',
						trigger: 'onClick',
						presetClass: 'emph',
						presetId: 6,
						durationMs: 100,
					},
				],
				transition: { type: 'none', advanceAfterMs: 1100 },
			},
			{ id: 's2', elements: [] },
		] as unknown as PptxSlide[];
		let index = $state(0);
		const controller = new PresentationController({
			getSlides: () => slides,
			getCurrentIndex: () => index,
			navigate: (next) => {
				index = next;
			},
		});
		destroy = $effect.root(() => {
			usePresentationEffects({
				controller,
				getPresenting: () => true,
				getCurrentIndex: () => index,
				getActiveSlide: () => slides[index],
				getStageRoot: () => null,
			});
		});
		flushSync();
		controller.advance();
		vi.advanceTimersByTime(1099);
		expect(index).toBe(0);
		vi.advanceTimersByTime(1);
		expect(index).toBe(1);
	});

	it('adds the transition to the authored time', () => {
		const advance = vi.fn();
		const slide = {
			id: 's2',
			elements: [],
			transition: { type: 'fade', durationMs: 500, advanceAfterMs: 2000 },
		} as unknown as PptxSlide;
		destroy = $effect.root(() => {
			usePresentationEffects({
				controller: stubController(advance),
				getPresenting: () => true,
				getCurrentIndex: () => 1,
				getActiveSlide: () => slide,
				getStageRoot: () => null,
			});
		});
		flushSync();

		vi.advanceTimersByTime(2499);
		expect(advance).not.toHaveBeenCalled();
		vi.advanceTimersByTime(1);
		expect(advance).toHaveBeenCalledOnce();
	});
});

// Issue #1146: PowerPoint's `S`, the toolbar button and the menu command.
describe('usePresentationEffects pause', () => {
	it('holds the timed advance across a hidden tab and resumes with the time left', () => {
		vi.useFakeTimers();
		vi.spyOn(document, 'hasFocus').mockReturnValue(true);
		const visibility = vi.spyOn(document, 'visibilityState', 'get');
		const slides = [
			{ id: 's1', elements: [], transition: { type: 'none', advanceAfterMs: 1000 } },
			{ id: 's2', elements: [] },
		] as unknown as PptxSlide[];
		let index = $state(0);
		const controller = new PresentationController({
			getSlides: () => slides,
			getCurrentIndex: () => index,
			navigate: (next) => {
				index = next;
			},
		});
		const destroy = $effect.root(() => {
			usePresentationEffects({
				controller,
				getPresenting: () => true,
				getCurrentIndex: () => index,
				getActiveSlide: () => slides[index],
				getStageRoot: () => null,
			});
		});
		try {
			flushSync();
			expect(controller.autoAdvanceState).toBe('running');
			vi.advanceTimersByTime(600);
			controller.toggleAutoAdvance();
			flushSync();
			expect(controller.autoAdvanceState).toBe('paused');
			for (const state of ['hidden', 'visible'] as const) {
				visibility.mockReturnValue(state);
				document.dispatchEvent(new Event('visibilitychange'));
			}
			vi.advanceTimersByTime(60_000);
			expect(index).toBe(0);

			controller.toggleAutoAdvance();
			flushSync();
			vi.advanceTimersByTime(399);
			expect(index).toBe(0);
			vi.advanceTimersByTime(1);
			flushSync();
			expect(index).toBe(1);
			expect(controller.autoAdvanceState).toBeUndefined();
		} finally {
			destroy();
			vi.useRealTimers();
			vi.restoreAllMocks();
		}
	});
});
