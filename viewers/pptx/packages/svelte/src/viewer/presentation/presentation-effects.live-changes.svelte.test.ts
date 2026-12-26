import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync } from 'svelte';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { PresentationController } from './presentation-controller.svelte';
import { usePresentationEffects } from './presentation-effects.svelte';

const slide = (id: string, more: object = {}) =>
	({
		id,
		elements: [],
		transition: { type: 'fade', durationMs: 100, advanceAfterMs: 900 },
		...more,
	}) as unknown as PptxSlide;

/** Keep Slides Updated: the slides of a running show change. */
describe('usePresentationEffects with live changes', () => {
	let destroy: (() => void) | undefined;
	let slides = $state.raw<PptxSlide[]>([]);
	let current = $state(0);

	beforeEach(() => {
		vi.useFakeTimers();
		slides = [slide('a'), slide('b')];
		current = 1;
	});
	afterEach(() => {
		destroy?.();
		destroy = undefined;
		vi.useRealTimers();
	});

	function present(): PresentationController {
		let controller!: PresentationController;
		destroy = $effect.root(() => {
			controller = new PresentationController({
				getSlides: () => slides,
				getCurrentIndex: () => current,
				navigate: (index) => {
					current = index;
				},
			});
			usePresentationEffects({
				controller,
				getPresenting: () => true,
				getCurrentIndex: () => current,
				getActiveSlide: () => slides[current],
				getStageRoot: () => null,
			});
		});
		flushSync();
		return controller;
	}

	function install(now: PptxSlide[], index: number, controller: PresentationController): void {
		controller.follow(index, now);
		slides = now;
		current = index;
		flushSync();
	}

	it('goes on with the slide, its effects and its time at another place', () => {
		const controller = present();
		const reset = vi.spyOn(controller.playback, 'reset');
		const advance = vi.spyOn(controller, 'advance').mockReturnValue(undefined);
		vi.advanceTimersByTime(600);
		install([slide('c'), slide('a'), slide('b', { notes: 'New' })], 2, controller);
		expect(controller.transition).toBeNull();
		expect(reset).not.toHaveBeenCalled();
		vi.advanceTimersByTime(400);
		expect(advance).toHaveBeenCalledOnce();
	});

	it('starts the slide over when its effects changed, without a transition', () => {
		const controller = present();
		const reset = vi.spyOn(controller.playback, 'reset');
		install([slide('c'), slide('a'), slide('b', { rawTiming: { changed: true } })], 2, controller);
		expect(reset).toHaveBeenCalledOnce();
		expect(controller.transition).toBeNull();
		// A step of the presenter is an ordinary one.
		current = 1;
		flushSync();
		expect(controller.transition).not.toBeNull();
	});
});
