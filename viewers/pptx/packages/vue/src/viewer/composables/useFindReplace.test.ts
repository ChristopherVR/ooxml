// oxlint-disable react-hooks/rules-of-hooks
import { createProgressiveDeckController, pendingSlide } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import type { Ref } from 'vue';
import { nextTick, ref, shallowRef } from 'vue';

import { useFindReplace } from './useFindReplace';
import { useSlideChangeSelection } from './useSlideChangeSelection';

/** A `showMatch` that only moves `activeSlideIndex`, for the tests that check navigation alone. */
const showOn =
	(activeSlideIndex: Ref<number>) =>
	(slideIndex: number): void => {
		activeSlideIndex.value = slideIndex;
	};

function textEl(id: string, text: string): PptxElement {
	return {
		type: 'text',
		id,
		x: 0,
		y: 0,
		width: 100,
		height: 40,
		text,
		textSegments: [{ text, style: {} }],
	} as PptxElement;
}

function slide(id: string, elements: PptxElement[]): PptxSlide {
	return { id, elements } as PptxSlide;
}

/** Look up a text element by id and narrow it, for asserting on `.text` / `.textSegments`. */
function findTextElement(
	slides: PptxSlide[],
	slideIndex: number,
	elementId: string,
): Extract<PptxElement, { type: 'text' }> {
	return slides[slideIndex].elements?.find((e) => e.id === elementId) as Extract<
		PptxElement,
		{ type: 'text' }
	>;
}

function makeSlides(): PptxSlide[] {
	return [
		slide('s1', [textEl('a', 'Hello world'), textEl('b', 'nothing here')]),
		slide('s2', [
			textEl('c', 'world peace'),
			{ type: 'image', id: 'img', x: 0, y: 0, width: 1, height: 1 } as PptxElement,
		]),
	];
}

describe('useFindReplace', () => {
	it('exposes a reactive match count over the live slides, at per-occurrence precision', () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });

		fr.query.value = 'world';
		expect(fr.matchCount.value).toBe(2);
	});

	it('counts every occurrence within a single element, not one match per element', () => {
		const slides = ref([slide('s1', [textEl('a', 'world world world')])]),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });

		fr.query.value = 'world';
		// Per-occurrence: 3 matches inside one element, not 1.
		expect(fr.matchCount.value).toBe(3);
	});

	it('next() cycles matches and moves the active slide', () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });
		fr.query.value = 'world';

		fr.next();
		expect(fr.currentMatch.value).toBe(1);
		expect(activeSlideIndex.value).toBe(1);
		fr.next();
		expect(fr.currentMatch.value).toBe(0);
		expect(activeSlideIndex.value).toBe(0);
	});

	it('prev() cycles backwards', () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });
		fr.query.value = 'world';

		fr.prev();
		expect(fr.currentMatch.value).toBe(1);
		expect(activeSlideIndex.value).toBe(1);
	});

	it('respects case sensitivity', () => {
		const slides = ref([slide('s1', [textEl('a', 'World'), textEl('b', 'world')])]),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });

		fr.matchCase.value = true;
		fr.query.value = 'world';
		expect(fr.matchCount.value).toBe(1);

		fr.matchCase.value = false;
		expect(fr.matchCount.value).toBe(2);
	});

	it('replaceAll rewrites text + segments and snapshots history', () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			pushHistory = vi.fn(),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory });

		fr.query.value = 'world';
		fr.replacement.value = 'earth';
		fr.replaceAll();

		expect(pushHistory).toHaveBeenCalledOnce();
		expect(findTextElement(slides.value, 0, 'a').text).toBe('Hello earth');
		expect(findTextElement(slides.value, 0, 'a').textSegments?.[0].text).toBe('Hello earth');
		expect(findTextElement(slides.value, 1, 'c').text).toBe('earth peace');
		// Query no longer matches after replacement.
		expect(fr.matchCount.value).toBe(0);
	});

	it('replaceAll replaces every occurrence within a single element, not just the first', () => {
		const slides = ref([slide('s1', [textEl('a', 'world world world')])]),
			activeSlideIndex = ref(0),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory: () => {} });

		fr.query.value = 'world';
		fr.replacement.value = 'earth';
		fr.replaceAll();

		expect(findTextElement(slides.value, 0, 'a').text).toBe('earth earth earth');
	});

	it('replaceCurrent only rewrites the focused occurrence', () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			pushHistory = vi.fn(),
			fr = useFindReplace({ slides, showMatch: showOn(activeSlideIndex), pushHistory });

		fr.query.value = 'world';
		fr.replacement.value = 'earth';
		fr.replaceCurrent();

		expect(pushHistory).toHaveBeenCalledOnce();
		expect(findTextElement(slides.value, 0, 'a').text).toBe('Hello earth');
		// Second match untouched, so one match remains.
		expect(findTextElement(slides.value, 1, 'c').text).toBe('world peace');
		expect(fr.matchCount.value).toBe(1);
	});

	it('selects the matched element, also across a slide change, which still clears otherwise', async () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			selected = ref<string[]>(['b']),
			// The viewer's own rule: a slide change drops the selection unless Find made it for that slide.
			slideSelection = useSlideChangeSelection({
				activeSlideIndex,
				goTo: (index) => {
					activeSlideIndex.value = index;
				},
				selectedElementIds: selected,
			}),
			fr = useFindReplace({
				slides,
				showMatch: slideSelection.showSlideSelection,
				pushHistory: () => {},
			});
		fr.query.value = 'world';
		await nextTick();
		expect(selected.value).toStrictEqual(['a']);
		fr.next();
		await nextTick();
		expect(activeSlideIndex.value).toBe(1);
		expect(selected.value).toStrictEqual(['c']);
		activeSlideIndex.value = 0;
		await nextTick();
		expect(selected.value).toStrictEqual([]);
	});

	it('closing the bar drops the matches; reopening searches again from the first', async () => {
		const slides = ref(makeSlides()),
			activeSlideIndex = ref(0),
			open = ref(true),
			fr = useFindReplace({
				slides,
				showMatch: showOn(activeSlideIndex),
				pushHistory: () => {},
				open,
			});
		fr.query.value = 'world';
		fr.next();
		expect(fr.currentMatch.value).toBe(1);
		open.value = false;
		await nextTick();
		expect(fr.matchCount.value).toBe(0);
		open.value = true;
		await nextTick();
		expect(fr.matchCount.value).toBe(2);
		expect(fr.currentMatch.value).toBe(0);
	});

	it('follows the host open flag both ways and keeps the bar open on Ctrl+H', async () => {
		const slides = ref(makeSlides());
		const open = ref(false);
		const fr = useFindReplace({ slides, showMatch: () => {}, pushHistory: () => {}, open });
		fr.toggle('find');
		await nextTick();
		expect(open.value).toBeTruthy();
		fr.query.value = 'world';
		expect(fr.matchCount.value).toBe(2);
		fr.toggle('replace');
		expect(fr.open.value).toBeTruthy();
		open.value = false;
		await nextTick();
		expect(fr.matchCount.value).toBe(0);
		open.value = true;
		await nextTick();
		expect(fr.matchCount.value).toBe(2);
	});
});

describe('useFindReplace while slides are still loading', () => {
	const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
	function loading() {
		const controller = createProgressiveDeckController(2);
		const first = slide('s1', [textEl('a', 'foo foo')]);
		const slides = shallowRef<PptxSlide[]>([first, pendingSlide(1)]);
		const pushHistory = vi.fn();
		const showMatch = vi.fn();
		const canEdit = ref(true);
		const fr = useFindReplace({
			slides,
			showMatch,
			pushHistory,
			progressiveDeck: () => controller,
			canEdit: () => canEdit.value,
		});
		fr.query.value = 'foo';
		fr.replacement.value = 'bar';
		return {
			controller,
			slides,
			pushHistory,
			showMatch,
			canEdit,
			fr,
			arrive: async () => {
				slides.value = [first, slide('s2', [textEl('b', 'foo')])];
				await nextTick();
			},
			texts: () => slides.value.map((one) => (one.elements[0] as { text?: string })?.text),
		};
	}

	it('finds the text of a slide that arrives, and keeps the current match', async () => {
		const h = loading();
		h.fr.next();
		const current = h.fr.currentMatch.value;
		expect(h.fr.matchCount.value).toBe(2);
		expect(h.fr.progress.value.partial).toMatchObject({ waiting: 1, missing: false });
		h.showMatch.mockClear();
		await h.arrive();
		expect(h.fr.matchCount.value).toBe(3);
		expect(h.fr.currentMatch.value).toBe(current);
		expect(h.fr.progress.value.partial).toBeNull();
		expect(h.showMatch).not.toHaveBeenCalled();
	});

	it('replaces in the whole deck once it is there, as one undo step', async () => {
		const h = loading();
		h.fr.replaceAll();
		expect(h.fr.progress.value.replaceAllWaiting).toBeTruthy();
		expect(h.pushHistory).not.toHaveBeenCalled();
		await h.arrive();
		h.controller.finish();
		await vi.waitFor(() => expect(h.controller.isWaiting()).toBeFalsy());
		expect(h.texts()).toStrictEqual(['bar bar', 'bar']);
		expect(h.pushHistory).toHaveBeenCalledOnce();
	});

	it('lapses when the deck has become read-only meanwhile', async () => {
		const h = loading();
		h.fr.replaceAll();
		h.canEdit.value = false;
		await h.arrive();
		h.controller.finish();
		await settle();
		expect(h.texts()).toStrictEqual(['foo foo', 'foo']);
		expect(h.fr.progress.value.replaceAllWaiting).toBeFalsy();
	});
});
