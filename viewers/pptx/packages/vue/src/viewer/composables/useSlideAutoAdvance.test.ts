// oxlint-disable react-hooks/rules-of-hooks
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createApp, ref } from 'vue';

import { useSlideAutoAdvance } from './useSlideAutoAdvance';

const timed = {
	id: 's1',
	elements: [],
	transition: { type: 'none', advanceAfterMs: 1000 },
} as unknown as PptxSlide;

describe('useSlideAutoAdvance', () => {
	beforeEach(() => {
		vi.useFakeTimers();
	});
	afterEach(() => {
		vi.useRealTimers();
	});

	it('spreads the effects of a slide over its time', () => {
		const effect = {
			targetId: 'box',
			trigger: 'onClick',
			presetClass: 'emph',
			presetId: 6,
			durationMs: 100,
		};
		const slide = {
			...timed,
			elements: [{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 }],
			nativeAnimations: [effect, effect],
			transition: { type: 'none', advanceAfterMs: 1100 },
		} as unknown as PptxSlide;
		vi.setSystemTime(0);
		const ticks: number[] = [];
		const position = ref(0);
		const app = createApp({
			setup() {
				useSlideAutoAdvance({
					slide,
					useTimings: true,
					suspended: () => position.value === 1,
					position,
					advance: () => {
						ticks.push(Date.now());
						if (ticks.length === 3) {
							position.value = 1;
						}
						return undefined;
					},
				});
				return () => null;
			},
		});
		app.mount(document.createElement('div'));
		vi.advanceTimersByTime(60_000);
		expect(ticks).toStrictEqual([300, 700, 1100]);
		app.unmount();
	});

	it('goes on by itself once a slide that was still parsing has arrived', () => {
		const position = ref(0);
		let there = false;
		const advance = vi.fn(() => {
			if (!there) {
				return () => there;
			}
			position.value = 1;
			return undefined;
		});
		const app = createApp({
			setup() {
				useSlideAutoAdvance({
					slide: timed,
					useTimings: true,
					suspended: () => position.value === 1,
					position,
					advance,
				});
				return () => null;
			},
		});
		app.mount(document.createElement('div'));
		vi.advanceTimersByTime(60_000);
		expect(advance).toHaveBeenCalledOnce();
		there = true;
		vi.advanceTimersByTime(250);
		expect(advance).toHaveBeenCalledTimes(2);
		expect(position.value).toBe(1);
		app.unmount();
	});
});
