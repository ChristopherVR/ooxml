import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import {
	applyRehearsalTimings,
	computeEntranceAnimationDelay,
	isClickAdvanceAllowed,
	resolveAutoAdvanceDelayMs,
	shouldLoopContinuously,
	sortEntranceAnimations,
} from './presentation-setup';

function slide(id: string): PptxSlide {
	return { id, rId: id, slideNumber: 1, elements: [] } as PptxSlide;
}

function slideWithAdvanceOnClick(value: boolean | undefined): PptxSlide {
	return {
		id: 's',
		rId: 's',
		slideNumber: 1,
		elements: [],
		transition: { type: 'fade', advanceOnClick: value },
	} as PptxSlide;
}

describe('presentation setup', () => {
	it('loops kiosk shows', () => {
		expect(shouldLoopContinuously({ showType: 'kiosk' })).toBeTruthy();
	});

	it('applies timings immutably', () => {
		const slides = [slide('one'), slide('two')];
		const result = applyRehearsalTimings(slides, { 1: 2500 });
		expect(result[0]).toBe(slides[0]);
		expect(result[1].transition?.advanceAfterMs).toBe(2500);
	});

	it('gates click-advance on the slide transition advanceOnClick flag', () => {
		// Blocked only when the flag is explicitly false.
		expect(isClickAdvanceAllowed(slideWithAdvanceOnClick(false))).toBeFalsy();
		// Allowed when true, undefined, when no transition, or no slide.
		expect(isClickAdvanceAllowed(slideWithAdvanceOnClick(true))).toBeTruthy();
		expect(isClickAdvanceAllowed(slideWithAdvanceOnClick(undefined))).toBeTruthy();
		expect(isClickAdvanceAllowed(slide('bare'))).toBeTruthy();
		expect(isClickAdvanceAllowed(undefined)).toBeTruthy();
	});

	it('resolves the timed auto-advance delay from the slide transition', () => {
		const timed = (advanceAfterMs: unknown, advanceOnClick?: boolean): PptxSlide =>
			({
				id: 's',
				rId: 's',
				slideNumber: 1,
				elements: [],
				transition: { type: 'fade', advanceAfterMs, advanceOnClick },
			}) as PptxSlide;

		expect(resolveAutoAdvanceDelayMs(timed(2500))).toBe(2500);
		// Zero is a real PowerPoint value ("After: 00:00"), not "no timing".
		expect(resolveAutoAdvanceDelayMs(timed(0))).toBe(0);
		// A slide authored advClick="0" advTm="10" is advanced solely by the timer.
		expect(resolveAutoAdvanceDelayMs(timed(10, false))).toBe(10);

		// No timing to honour.
		expect(resolveAutoAdvanceDelayMs(slide('bare'))).toBeUndefined();
		expect(resolveAutoAdvanceDelayMs(undefined)).toBeUndefined();
		expect(resolveAutoAdvanceDelayMs(timed(-1))).toBeUndefined();
		expect(resolveAutoAdvanceDelayMs(timed(Number.NaN))).toBeUndefined();
		expect(resolveAutoAdvanceDelayMs(timed('2500'))).toBeUndefined();

		// Manual-advance shows ignore authored timings; an unset flag keeps them.
		expect(resolveAutoAdvanceDelayMs(timed(2500), { useTimings: false })).toBeUndefined();
		expect(resolveAutoAdvanceDelayMs(timed(2500), { useTimings: true })).toBe(2500);
		expect(resolveAutoAdvanceDelayMs(timed(2500), {})).toBe(2500);
	});

	// PowerPoint 16, watched through its object model: two clicks of 0.5 s on a slide of 6 s start
	// at 1.6 s and 4.1 s and the slide leaves at 5.9 s; effects that need longer keep the slide.
	it('spreads the effects that would wait for a click over the time of the slide', () => {
		const built = (advanceAfterMs: number, durations: readonly number[], auto = false) =>
			({
				id: 's',
				rId: 's',
				slideNumber: 1,
				elements: [{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 }],
				nativeAnimations: durations.map((durationMs, index) => ({
					targetId: 'box',
					trigger: auto && index === 0 ? 'afterPrevious' : 'onClick',
					groupAutoStart: auto && index === 0,
					presetClass: 'entr',
					presetId: 10,
					durationMs,
				})),
				transition: { type: 'none', advanceAfterMs },
			}) as unknown as PptxSlide;
		const ticks = (slide: PptxSlide, count: number) =>
			Array.from({ length: count }, (_, step) => resolveAutoAdvanceDelayMs(slide, { step }));
		expect(ticks(built(6000, [500, 1000]), 3)).toStrictEqual([1500, 2000, 2500]);
		// The first effect starts by itself: one step fewer.
		expect(ticks(built(6000, [500, 1000], true), 2)).toStrictEqual([2750, 3250]);
		expect(ticks(built(1000, [2000, 2000]), 3)).toStrictEqual([0, 2000, 2000]);
		expect(ticks(built(6000, []), 1)).toStrictEqual([6000]);
		expect(resolveAutoAdvanceDelayMs(built(6000, [500, 1000]), { showWithAnimation: false })).toBe(
			6000,
		);
	});

	it('sorts entrance animations and computes stagger delay', () => {
		const result = sortEntranceAnimations([
			{ elementId: 'later', entrance: true, order: 2 },
			{ elementId: 'ignored' },
			{ elementId: 'first', entrance: true, order: 1 },
		]);
		expect(result.map(({ elementId }) => elementId)).toStrictEqual(['first', 'later']);
		expect(computeEntranceAnimationDelay(100, 2)).toBe(220);
	});
});
