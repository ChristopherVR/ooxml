/** The slide show as the live changes of the presentation see it. */
import { renderHook } from '@testing-library/react';
import type { LiveDocumentController, RunningShow } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { useLiveShow } from './useLiveShow';
import type { UseLiveShowInput } from './useLiveShow';

const slide = (id: string, more: object = {}) =>
	({ id, elements: [], ...more }) as unknown as PptxSlide;

function setup() {
	const end = vi.fn();
	const started: RunningShow[] = [];
	const presentation = {
		presentationSlideIndex: 1,
		endOfShowVisible: false,
		transitionOverlay: null as object | null,
		audienceDeckChanged: vi.fn(),
		runPresentationEntranceAnimations: vi.fn(),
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
		containerRef: { current: null },
		presentation,
		annotations,
	} as unknown as UseLiveShowInput;
	const hook = renderHook((props: UseLiveShowInput) => useLiveShow(props), {
		initialProps: input,
	});
	const update = (more: Partial<UseLiveShowInput>) =>
		hook.rerender(Object.assign(input, more) && { ...input });
	return { update, started, end, presentation, annotations, input };
}

it('runs for as long as the show does and names the slide on screen', () => {
	const { update, started, end, presentation, annotations } = setup();
	expect(started).toHaveLength(0);
	update({ isPresenting: true });
	expect(started[0]!.slideId()).toBe('b');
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

it.each([
	['goes on at its step when only the content changes', {}, 0],
	['starts the slide over when its effects are others', { animations: [{}] }, 1],
])('%s', (_name, more, restarts) => {
	const { update, started, presentation, annotations, input } = setup();
	update({ isPresenting: true });
	const before = input.slides;
	const now = [slide('c'), slide('a'), slide('b', { notes: 'New', ...more })];
	const place = (index: number) => index + 1;
	started[0]!.changing({ before, now, slideAt: place, place });
	expect(presentation.audienceDeckChanged).toHaveBeenCalledWith(before, now);
	expect(annotations.moveSlides).toHaveBeenCalledWith(place);
	presentation.presentationSlideIndex = 2;
	update({ slides: now });
	expect(presentation.runPresentationEntranceAnimations).toHaveBeenCalledTimes(restarts);
	if (restarts) {
		expect(presentation.runPresentationEntranceAnimations).toHaveBeenCalledWith(2);
	}
});
