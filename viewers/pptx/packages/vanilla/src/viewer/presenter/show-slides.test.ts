/** The slides a running show remembers while others change the deck. */
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';

import { createInitialViewerState, createStore } from '../state';
import type { ViewerState } from '../state';
import { showSlideOrder, trackLastPresentedSlide } from './show-slides';

const slides = (ids: string, hidden = '') =>
	[...ids].map((id) => ({
		id,
		rId: id,
		elements: [],
		hidden: hidden.includes(id),
	})) as unknown as PptxSlide[];

const setup = (more: Partial<ViewerState> = {}) =>
	createStore<ViewerState>({
		...createInitialViewerState(),
		presenting: true,
		slides: slides('abcd'),
		...more,
	});

it('runs through the custom show without the slides that are hidden', () => {
	const store = setup({
		slides: slides('abcd', 'b'),
		customShows: [{ id: 'one', name: 'One', slideRIds: ['d', 'b', 'a'] }],
	});
	expect(showSlideOrder(store.get())).toStrictEqual([0, 2, 3]);
	store.set({ activeCustomShowId: 'one' });
	expect(showSlideOrder(store.get())).toStrictEqual([3, 0]);
});

it('goes back to the same last slide when others add or remove slides', () => {
	const store = setup();
	const last = trackLastPresentedSlide(store);
	store.set({ currentSlide: 1 });
	store.set({ currentSlide: 3 });
	expect(last.get()).toBe(1);
	// The slide on screen is not left when it only gets another index.
	store.set({ slides: slides('xabcd'), currentSlide: 4 });
	expect(last.get()).toBe(2);
	store.set({ slides: slides('xacd'), currentSlide: 3 });
	expect(last.get()).toBeNull();
	store.set({ currentSlide: 0 });
	expect(last.get()).toBe(3);
	store.set({ presenting: false });
	expect(last.get()).toBeNull();
	last.dispose();
});
