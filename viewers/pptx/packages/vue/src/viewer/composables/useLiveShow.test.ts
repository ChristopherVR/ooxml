/** The slide show as the live changes of the presentation see it. */
import type { LiveDocumentController, RunningShow } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';
import { effectScope, nextTick, ref, shallowRef } from 'vue';

import { useAnimationPlayback } from './useAnimationPlayback';
import { useLiveShow } from './useLiveShow';
import type { UseLiveShowInput } from './useLiveShow';
import { usePresentationNavigation } from './usePresentationNavigation';
import type { UsePresentationNavigationOptions } from './usePresentationNavigation';

const slide = (id: string, more: object = {}) =>
	({ id, elements: [], transition: { type: 'fade' }, ...more }) as unknown as PptxSlide;

it('goes along with its slide, without a transition or a word to the editor', async () => {
	let show: RunningShow | undefined;
	const end = vi.fn();
	const close = vi.fn();
	const isAsking = ref(false);
	const slides = shallowRef([slide('a'), slide('b')]);
	const onSlideChange = vi.fn();
	const annotations = { currentStroke: ref(null as object | null), moveSlides: vi.fn() };
	const session = { deckChanged: vi.fn() };
	const actions = { followSlides: vi.fn() };
	const own = effectScope();
	const nav = own.run(() => {
		const made = usePresentationNavigation({
			slides: () => slides.value,
			startIndex: () => 1,
			onSlideChange,
		} as unknown as UsePresentationNavigationOptions);
		useLiveShow({
			live: {
				startShow: (running: RunningShow) => {
					show = running;
					return end;
				},
			} as unknown as LiveDocumentController,
			overlayRef: ref(null),
			nav: made,
			showOrder: { indexes: ref([1, 0]) },
			actions,
			annotations,
			session,
			end: close,
			isOver: () => isAsking.value,
		} as unknown as UseLiveShowInput);
		return made;
	})!;
	expect(show!.slideId()).toBe('b');
	expect(show!.order!()).toEqual([1, 0]);
	annotations.currentStroke.value = {};
	expect(show!.isMoving!()).toBe(true);

	show!.end!();
	expect(close).toHaveBeenCalledOnce();
	expect(show!.isOver!()).toBe(false);
	isAsking.value = true;
	expect(show!.isOver!()).toBe(true);

	const before = slides.value;
	const now = [slide('c'), slide('a'), slide('b')];
	const place = (index: number) => index + 1;
	const change = { before, now, slideAt: place, place };
	show!.changing(change);
	expect(actions.followSlides).toHaveBeenCalledWith(change);
	slides.value = now;
	await nextTick();
	expect(session.deckChanged).toHaveBeenCalledWith(before, now);
	expect(annotations.moveSlides).toHaveBeenCalledWith(place);
	expect([nav.currentIndex.value, show!.slideId()]).toEqual([2, 'b']);
	expect(nav.transitionState.value).toBeNull();
	expect(onSlideChange).not.toHaveBeenCalled();
	// The next step is an ordinary one again.
	nav.goTo(1);
	await nextTick();
	expect(onSlideChange).toHaveBeenCalledWith(1);
	expect(nav.transitionState.value).not.toBeNull();
	own.stop();
	expect(end).toHaveBeenCalledOnce();
});

it('keeps the state of the effects while only the content of the slide changes', async () => {
	const shown = shallowRef(slide('a'));
	const scope = effectScope();
	const playback = scope.run(() => useAnimationPlayback({ slide: shown }))!;
	const states = playback.presentationElementStates.value;
	shown.value = slide('a', { notes: 'New' });
	await nextTick();
	expect(playback.presentationElementStates.value).toBe(states);
	shown.value = slide('b');
	await nextTick();
	expect(playback.presentationElementStates.value).not.toBe(states);
	scope.stop();
});
