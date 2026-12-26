// @vitest-environment happy-dom
/** The slide show as the live changes of the presentation see it. */
import type { LiveDocumentController, RunningShow } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import { renderHook } from '../../render.test-support';
import { useLiveShow } from './useLiveShow';
import type { UseLiveShowInput } from './useLiveShow';

const slide = (id: string, more: object = {}) =>
	({ id, elements: [], ...more }) as unknown as PptxSlide;

const mounted: (() => void)[] = [];
afterEach(() => mounted.splice(0).forEach((unmount) => unmount()));

function setup() {
	const end = vi.fn();
	const started: RunningShow[] = [];
	const presentation = {
		presentationSlideIndex: 1,
		endOfShowVisible: false,
		transitionOverlay: null as object | null,
		audienceDeckChanged: vi.fn(),
		runPresentationEntranceAnimations: vi.fn(),
		scheduleAutoAdvanceForSlide: vi.fn(),
		followSlides: vi.fn(),
	};
	const annotations = { currentStroke: null as object | null, moveSlides: vi.fn() };
	const input = {
		controller: {
			startShow: (show: RunningShow) => {
				started.push(show);
				return end;
			},
		} as unknown as LiveDocumentController,
		isPresenting: false,
		slides: [slide('a'), slide('b')],
		visibleSlideIndexes: [1, 0],
		containerRef: { current: null },
		presentation,
		annotations,
		endShow: vi.fn(),
		isOver: () => false,
	} as unknown as UseLiveShowInput;
	const hook = renderHook(useLiveShow, input);
	mounted.push(hook.unmount);
	const update = (more: Partial<UseLiveShowInput>) =>
		hook.rerender(Object.assign(input, more) && { ...input });
	return { update, started, end, presentation, annotations, input };
}

it('runs for as long as the show does and names the slide on screen', () => {
	const { update, started, end, presentation, annotations } = setup();
	expect(started).toHaveLength(0);
	update({ isPresenting: true });
	expect(started[0]!.slideId()).toBe('b');
	expect(started[0]!.order!()).toEqual([1, 0]);
	expect(started[0]!.isMoving!()).toBe(false);
	annotations.currentStroke = {};
	expect(started[0]!.isMoving!()).toBe(true);
	presentation.endOfShowVisible = true;
	expect(started[0]!.slideId()).toBeUndefined();
	update({});
	expect(started).toHaveLength(1);
	update({ isPresenting: false });
	expect(end).toHaveBeenCalledOnce();
});

it('can be ended, and tells when it only asks about its ink', () => {
	const { update, started, input } = setup();
	update({ isPresenting: true });
	started[0]!.end!();
	expect(input.endShow).toHaveBeenCalledOnce();
	expect(started[0]!.isOver!()).toBe(false);
	update({ isOver: () => true });
	expect(started[0]!.isOver!()).toBe(true);
	expect(started).toHaveLength(1);
});

it.each([
	['goes on at its step when only the content changes', {}, 0, 0],
	['starts the slide over when its effects are others', { animations: [{}] }, 1, 1],
	['starts only the time over when that is another', { transition: { advanceAfterMs: 9 } }, 0, 1],
])('%s', (_name, more, restarts, timers) => {
	const { update, started, presentation, annotations, input } = setup();
	update({ isPresenting: true });
	const before = input.slides;
	const now = [slide('c'), slide('a'), slide('b', { notes: 'New', ...more })];
	const place = (index: number) => index + 1;
	const change = { before, now, slideAt: place, place };
	started[0]!.changing(change);
	expect(presentation.audienceDeckChanged).toHaveBeenCalledWith(before, now);
	expect(annotations.moveSlides).toHaveBeenCalledWith(place);
	expect(presentation.followSlides).toHaveBeenCalledWith(change);
	presentation.presentationSlideIndex = 2;
	update({ slides: now });
	expect(presentation.runPresentationEntranceAnimations).toHaveBeenCalledTimes(restarts);
	expect(presentation.scheduleAutoAdvanceForSlide).toHaveBeenCalledTimes(timers);
	if (restarts) {
		expect(presentation.runPresentationEntranceAnimations).toHaveBeenCalledWith(2);
	}
	if (timers) {
		expect(presentation.scheduleAutoAdvanceForSlide).toHaveBeenCalledWith(2);
	}
});

it('does not leave the black slide at the end by itself', () => {
	const { update, started, presentation, input } = setup();
	update({ isPresenting: true });
	presentation.endOfShowVisible = true;
	const now = [slide('a')];
	started[0]!.changing({ before: input.slides, now, slideAt: () => 0, place: () => undefined });
	presentation.presentationSlideIndex = 0;
	update({ slides: now });
	expect(presentation.scheduleAutoAdvanceForSlide).not.toHaveBeenCalled();
});
