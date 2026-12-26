/** The slide show as the live changes of the presentation see it. */
import type { RunningShow } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { attachLiveShow } from './live-show';
import type { LiveShowDeps } from './live-show';

it('tells the live changes about each show and moves everything that counts slides', () => {
	const slides = [{ id: 'a' }, { id: 'b' }] as unknown as PptxSlide[];
	const state = {
		presenting: false,
		endOfShow: false,
		slides,
		currentSlide: 1,
		customShows: [],
		activeCustomShowId: null,
		presentationProperties: {},
	};
	let changed = (): void => undefined;
	const unsubscribe = vi.fn();
	const shows: RunningShow[] = [];
	const end = vi.fn();
	const deps = {
		live: {
			startShow: (show: RunningShow) => {
				shows.push(show);
				return end;
			},
		},
		store: {
			get: () => state,
			subscribe: (listener: () => void) => {
				changed = listener;
				return unsubscribe;
			},
		},
		session: { deckChanged: vi.fn() },
		playback: { isTransitioning: vi.fn(() => false), follow: vi.fn() },
		annotations: { isDrawing: vi.fn(() => true), moveSlides: vi.fn() },
		root: () => document.body,
	};
	const detach = attachLiveShow(deps as unknown as LiveShowDeps);
	expect(shows).toHaveLength(0);
	state.presenting = true;
	changed();
	changed();
	expect(shows).toHaveLength(1);
	const [show] = shows;
	expect([show.stage(), show.slideId(), show.isMoving?.()]).toStrictEqual([
		document.body,
		'b',
		true,
	]);
	expect(show.order?.()).toStrictEqual([0, 1]);
	const place = (index: number) => index + 1;
	const now = [{ id: 'c' } as PptxSlide, ...slides];
	show.changing({ before: slides, now, slideAt: place, place });
	expect(deps.session.deckChanged).toHaveBeenCalledWith(slides, now);
	expect(deps.annotations.moveSlides).toHaveBeenCalledWith(place);
	expect(deps.playback.follow).toHaveBeenCalledWith(2, place);
	state.endOfShow = true;
	expect(show.slideId()).toBeUndefined();
	detach();
	expect(end).toHaveBeenCalledOnce();
	expect(unsubscribe).toHaveBeenCalledOnce();
});
