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

	it('shares the time of a narrated slide between the steps that would wait for a click', () => {
		const told = (isNarration: boolean, triggers: readonly string[]): PptxSlide =>
			({
				id: 's',
				rId: 's',
				slideNumber: 1,
				elements: [
					{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 },
					{ id: 'voice', type: 'media', mediaType: 'audio', isNarration },
				],
				nativeAnimations: triggers.map((trigger, index) => ({
					targetId: 'box',
					trigger,
					groupAutoStart: index === 0 && trigger !== 'onClick',
					presetClass: 'entr',
					presetId: 10,
					durationMs: 500,
				})),
				transition: { type: 'none', advanceAfterMs: 6000 },
			}) as unknown as PptxSlide;
		const clicks = ['onClick', 'withPrevious', 'onClick'];
		expect(resolveAutoAdvanceDelayMs(told(true, clicks))).toBe(2000);
		expect(resolveAutoAdvanceDelayMs(told(true, clicks), { showWithAnimation: false })).toBe(6000);
		expect(resolveAutoAdvanceDelayMs(told(true, []))).toBe(6000);
		// The first effect starts by itself.
		expect(resolveAutoAdvanceDelayMs(told(true, ['afterPrevious', 'onClick']))).toBe(3000);
		expect(resolveAutoAdvanceDelayMs(told(false, clicks))).toBe(6000);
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
