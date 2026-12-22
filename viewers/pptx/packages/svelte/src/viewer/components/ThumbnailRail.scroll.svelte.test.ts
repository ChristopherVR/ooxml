/** The rail follows the current slide, and stays where the user scrolled it when the deck changes. */
import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { expect, it } from 'vitest';

import ThumbnailRail from './ThumbnailRail.svelte';

const deck = (length: number): PptxSlide[] =>
	Array.from({ length }, (_, index) => ({
		id: `s${index}`,
		rId: `rId${index}`,
		slideNumber: index + 1,
		elements: [],
	}));

it('moves for a new current slide, not when the rest of a long deck arrives', () => {
	const target = document.createElement('div');
	document.body.append(target);
	const props = $state({
		slides: deck(20),
		canvasSize: { width: 960, height: 540 },
		mediaDataUrls: new Map<string, string>(),
		current: 0,
		deckLoad: 1,
		onselect: () => undefined,
	});
	const rail = mount(ThumbnailRail, { target, props });
	try {
		flushSync();
		const list = target.querySelector<HTMLElement>('[data-pptx-chrome="slide-list"]')!;
		list.scrollTop = 1500;
		props.slides = deck(80);
		flushSync();
		expect(list.scrollTop).toBe(1500);
		// Another deck opens at the same slide.
		props.deckLoad = 2;
		flushSync();
		expect(list.scrollTop).toBe(0);
		props.current = 1;
		flushSync();
		expect(list.scrollTop).toBeLessThan(200);
	} finally {
		unmount(rail);
		target.remove();
	}
});
