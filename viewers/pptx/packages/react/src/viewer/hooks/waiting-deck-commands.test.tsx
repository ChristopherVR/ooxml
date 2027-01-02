// @vitest-environment happy-dom
/**
 * Apply To All and Replace All that both waited for a long deck. React shows an edit one render
 * after it was made, and Replace All works from the last render: neither edit may be lost to that.
 */
import { createProgressiveDeckController, pendingSlide } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import React from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';

import { useApplyTransitionToAll } from './useApplyTransitionToAll';
import { useFindReplace } from './useFindReplace';
import { useSlideState } from './useSlideState';

const slide = (id: string, text: string): PptxSlide =>
	({
		id,
		rId: id,
		slideNumber: 1,
		elements: [
			{
				id: `${id}-t`,
				type: 'text',
				x: 0,
				y: 0,
				width: 9,
				height: 9,
				text,
				textSegments: [{ text, style: {} }],
			},
		],
	}) as unknown as PptxSlide;

afterEach(() => vi.unstubAllGlobals());

it.each([
	['Apply To All first', true],
	['Replace All first', false],
])('keeps both edits, each seen by the save asked after it: %s', async (_name, applyFirst) => {
	// React's own timing, not that of `act`: a render comes some time after the edit.
	vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', false);
	let state!: ReturnType<typeof useSlideState>;
	let find!: ReturnType<typeof useFindReplace>;
	let apply!: () => void;
	const controller = createProgressiveDeckController(2, undefined, undefined, () =>
		state.areSlidesShown(),
	);
	function Harness() {
		state = useSlideState();
		state.progressiveDeckRef.current = controller;
		apply = useApplyTransitionToAll({
			transition: { type: 'fade', durationMs: 700 },
			canEdit: true,
			updateSlides: state.setSlides,
			markDirty: () => undefined,
			progressiveDeckRef: state.progressiveDeckRef,
			label: 'Apply To All',
		});
		find = useFindReplace({
			slides: state.slides,
			mode: 'edit',
			onShowMatch: () => undefined,
			onUpdateSlides: state.setSlides,
			onMarkDirty: () => undefined,
			progressiveDeckRef: state.progressiveDeckRef,
		});
		return null;
	}
	const root = createRoot(document.createElement('div'));
	root.render(<Harness />);
	try {
		await vi.waitFor(() => expect(find).toBeDefined());
		const first = slide('a', 'foo');
		state.setSlides([first, pendingSlide(1)]);
		expect(state.areSlidesShown()).toBe(false);
		await vi.waitFor(() => expect(state.areSlidesShown()).toBe(true));
		expect(state.slides).toHaveLength(2);
		find.setFindReplaceOpen(true);
		find.setFindQuery('foo');
		find.setReplaceQuery('bar');
		await vi.waitFor(() => expect(find.findResults).toHaveLength(1));

		const texts = (slides: PptxSlide[]) =>
			slides.map((one) => (one.elements[0] as { text?: string }).text);
		const faded = (slides: PptxSlide[]) => slides.map((one) => one.transition?.type);
		let saved: PptxSlide[] = [];
		const ask = [() => apply(), () => find.handleReplaceAll()];
		if (!applyFirst) {
			ask.reverse();
		}
		ask[0]!();
		// A save reads the slides of the last render.
		void controller.whenSettled()?.then(() => (saved = state.slides));
		ask[1]!();
		state.setSlides([first, slide('b', 'a foo')]);
		controller.finish();
		await vi.waitFor(() => expect(controller.isWaiting()).toBe(false), 5000);
		expect(faded(state.slides)).toStrictEqual(['fade', 'fade']);
		expect(texts(state.slides)).toStrictEqual(['bar', 'a bar']);
		expect(faded(saved)).toStrictEqual(applyFirst ? ['fade', 'fade'] : [undefined, undefined]);
		expect(texts(saved)).toStrictEqual(applyFirst ? ['foo', 'a foo'] : ['bar', 'a bar']);
	} finally {
		root.unmount();
	}
});
