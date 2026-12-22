// @vitest-environment happy-dom
import type { PptxHandler, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { isPendingSlide } from '../render/controller/progressive-deck-controller';
import type { ProgressiveOpening, ProgressiveRewrite } from './progressive-open-session';
import {
	PROGRESSIVE_OPEN_MIN_SLIDES,
	createProgressiveSlidePreview,
} from './progressive-slide-preview';

const TOTAL = PROGRESSIVE_OPEN_MIN_SLIDES;
const handler = { getImageData: async () => undefined } as unknown as PptxHandler;

const slideAt = (index: number): PptxSlide => ({
	id: `ppt/slides/slide${index + 1}.xml`,
	rId: `rId${index + 2}`,
	slideNumber: index + 1,
	elements: [],
	notes: `parsed ${index}`,
});

function setup(options: { allowed?: boolean; initialSlide?: number; final?: boolean } = {}) {
	const root = document.createElement('div');
	root.innerHTML =
		'<div data-ribbon-group="design.themes"></div><div data-ribbon-group="home.font"></div>';
	document.body.append(root);
	let live: PptxSlide[] = [];
	let opening: ProgressiveOpening | undefined;
	let busy = false;
	let current = true;
	const fill = vi.fn((rewrite: ProgressiveRewrite) => {
		live = rewrite(live);
	});
	const preview = createProgressiveSlidePreview({
		getRoot: () => root,
		translate: createTranslator(),
		isCurrent: () => current,
		initialSlide: options.initialSlide,
		editor: {
			blobUrls: [],
			allowed: () => options.allowed ?? true,
			open(next) {
				opening = next;
				live = next.slides;
			},
			fill,
			isBusy: () => busy,
		},
	});
	const show = (index: number, total = TOTAL) =>
		preview.show(handler, {
			slide: slideAt(index),
			index,
			total,
			width: 960,
			height: 540,
			theme: undefined,
			...(options.final
				? {
						readOnlyMarks: {
							customProperties: [{ name: '_MarkAsFinal', type: 'bool', value: 'true' }],
						},
					}
				: {}),
		});
	return {
		root,
		preview,
		show,
		fill,
		live: () => live,
		edit: (next: (slides: PptxSlide[]) => PptxSlide[]) => {
			live = opening!.controller.acceptSlides(live, next(live));
		},
		opening: () => opening,
		setBusy: (next: boolean) => (busy = next),
		supersede: () => (current = false),
	};
}

afterEach(() => document.body.replaceChildren());

it('opens at the first slide to show and keeps edits, moves and deletions as slides arrive', async () => {
	const deck = setup({ initialSlide: 1 });
	await deck.show(0);
	expect(deck.opening()).toBeUndefined();
	await deck.show(1);
	expect(deck.opening()).toMatchObject({ activeSlideIndex: 1, width: 960, height: 540 });
	expect(deck.live().filter((slide) => !isPendingSlide(slide))).toHaveLength(2);

	// Edit slide 1, delete the pending slide 3 and move the last (pending) slide to the front.
	deck.edit((slides) => {
		const [first, second, , ...rest] = slides as [PptxSlide, PptxSlide, PptxSlide];
		const last = (rest as PptxSlide[]).pop()!;
		return [last, { ...first, notes: 'edited' }, second, ...(rest as PptxSlide[])];
	});
	for (let index = 2; index < TOTAL; index++) await deck.show(index);
	const loaded = Array.from({ length: TOTAL }, (_, index) => slideAt(index));
	const result = await deck.preview.settle(loaded);
	const slides = result!.rewrite(deck.live());

	expect(slides).toHaveLength(TOTAL - 1);
	expect(slides[0]?.id).toBe(slideAt(TOTAL - 1).id);
	expect(slides[1]?.notes).toBe('edited');
	expect(slides.some((slide) => slide.id === slideAt(2).id)).toBe(false);
	expect(slides.some(isPendingSlide)).toBe(false);
	// Batches grow, so the binding compares its deck a handful of times, not once per slide.
	expect(deck.fill.mock.calls.length).toBeLessThan(6);
});

it('holds the ribbon groups that need the whole deck until the binding finishes', async () => {
	const deck = setup();
	await deck.show(0);
	const [design, font] = deck.root.querySelectorAll<HTMLElement>('[data-ribbon-group]');
	expect(design?.inert).toBe(true);
	expect(font?.inert).toBeFalsy();
	expect(deck.root.querySelector('[data-pptx-loading-slides]')?.textContent).toContain('1');
	const { controller } = deck.opening()!;
	const saved = controller.whenComplete(() => 'saved');
	expect(deck.root.querySelector('[role="status"]')?.textContent).not.toBe('');

	for (let index = 1; index < TOTAL; index++) await deck.show(index);
	await deck.preview.settle([]);
	deck.preview.dispose();
	expect(controller.getSnapshot()).toMatchObject({ failed: false, complete: false });
	controller.finish();
	await expect(saved).resolves.toBe('saved');
	expect(design?.inert).toBe(false);
	expect(deck.root.querySelector('[data-pptx-loading-slides]')).toBeNull();
});

it('waits for a running gesture before it installs slides', async () => {
	const deck = setup();
	await deck.show(0);
	deck.setBusy(true);
	for (let index = 1; index < TOTAL; index++) await deck.show(index);
	expect(deck.fill).not.toHaveBeenCalled();
	let settled = false;
	const result = deck.preview.settle([]).then(() => (settled = true));
	await new Promise((resolve) => setTimeout(resolve, 80));
	expect(settled).toBe(false);
	deck.setBusy(false);
	await result;
	expect(settled).toBe(true);
});

it('drops a waiting save when the load fails or another one replaces it', async () => {
	const deck = setup();
	await deck.show(0);
	const { controller } = deck.opening()!;
	const saved = controller.whenComplete(() => 'saved');
	deck.supersede();
	await expect(deck.show(1)).rejects.toThrow(/superseded/u);
	deck.preview.dispose();
	await expect(saved).rejects.toThrow(/did not finish/u);
	expect(controller.getSnapshot().failed).toBe(true);
});

it('opens whole when the host refuses, the deck is short or marked as final', async () => {
	const final = setup({ final: true });
	await final.show(0);
	expect(final.opening()).toBeUndefined();
	const refused = setup({ allowed: false });
	await refused.show(0);
	expect(refused.opening()).toBeUndefined();
	expect(await refused.preview.settle([])).toBeUndefined();
	const short = setup();
	await short.show(0, TOTAL - 1);
	expect(short.opening()).toBeUndefined();
});
