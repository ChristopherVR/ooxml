// @vitest-environment happy-dom
import { createProgressiveDeckController, pendingSlide } from 'ooxml-ui/pptx';
import type { ProgressiveDeckController } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxSlideTransition } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { useApplyTransitionToAll } from './useApplyTransitionToAll';

const FADE: PptxSlideTransition = { type: 'fade', durationMs: 700 };
const slide = (id: string): PptxSlide => ({ id, rId: id, slideNumber: 1, elements: [] });
let root: Root;

beforeEach(() => {
	root = createRoot(document.createElement('div'));
});
afterEach(() => act(() => root.unmount()));

function setup(deck: ProgressiveDeckController | null) {
	let slides = [slide('a'), deck ? pendingSlide(1) : slide('b')];
	let apply!: () => void;
	const updateSlides = vi.fn((updater: (prev: PptxSlide[]) => PptxSlide[]) => {
		slides = updater(slides);
	});
	const markDirty = vi.fn();
	function Harness({ canEdit, transition }: { canEdit: boolean; transition: PptxSlideTransition }) {
		apply = useApplyTransitionToAll({
			transition,
			canEdit,
			updateSlides,
			markDirty,
			progressiveDeckRef: { current: deck },
			label: 'Apply To All',
		});
		return null;
	}
	const render = (canEdit = true, transition = FADE) =>
		act(() => root.render(<Harness canEdit={canEdit} transition={transition} />));
	render();
	return {
		render,
		updateSlides,
		markDirty,
		press: () => apply(),
		arrive: () => (slides = [slides[0]!, slide('b')]),
		types: () => slides.map((one) => one.transition?.type),
	};
}
const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

it('gives every slide the transition in one edit', () => {
	const h = setup(null);
	h.press();
	expect(h.types()).toStrictEqual(['fade', 'fade']);
	expect(h.updateSlides).toHaveBeenCalledOnce();
	expect(h.markDirty).toHaveBeenCalledOnce();
});

it('waits for the whole deck, and then uses the transition it was pressed with', async () => {
	const deck = createProgressiveDeckController(2);
	const h = setup(deck);
	h.press();
	expect(h.updateSlides).not.toHaveBeenCalled();
	h.render(true, { type: 'push' });
	h.arrive();
	deck.finish();
	await vi.waitFor(() => expect(deck.isWaiting()).toBe(false));
	expect(h.types()).toStrictEqual(['fade', 'fade']);
	expect(h.updateSlides).toHaveBeenCalledOnce();
});

it('lapses when the deck has become read-only meanwhile', async () => {
	const deck = createProgressiveDeckController(2);
	const h = setup(deck);
	h.press();
	h.render(false);
	deck.finish();
	await settle();
	expect(h.updateSlides).not.toHaveBeenCalled();
	expect(deck.getSnapshot().missed).toStrictEqual(['Apply To All']);
});
