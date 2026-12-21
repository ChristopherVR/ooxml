// @vitest-own-worker: mounts several full viewers; see region-customization.test-support.ts.
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it } from 'vitest';

import { destroyMounted, mount, storeOf } from './region-customization.test-support';
import type { PptxViewerOptions } from './types';
import { menuItem } from './ui/context-menu.test-support';

afterEach(destroyMounted);

const slides = (): PptxSlide[] =>
	Array.from({ length: 3 }, (_unused, index) => ({
		id: `s${index + 1}`,
		rId: `rId${index + 1}`,
		slideNumber: index + 1,
		elements: [],
	})) as PptxSlide[];

function mountDeck(options: PptxViewerOptions) {
	const { container, viewer } = mount(options);
	const store = storeOf(viewer);
	store.set({ slides: slides() });
	const row = (index: number): HTMLElement =>
		container.querySelectorAll<HTMLElement>('[data-pptx-chrome="slide-row"]')[index]!;
	return {
		viewer,
		row,
		menu: () => menuItem('duplicate'),
		slideCount: () => store.get().slides.length,
		/** Right-click a row; true when the browser's own menu was replaced. */
		rightClick: (index: number): boolean =>
			!row(index).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })),
		pressEnter: (index: number) =>
			row(index).dispatchEvent(
				new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }),
			),
	};
}

describe('slide thumbnail menu on a read-only deck', () => {
	it.each([
		['readOnly', { editable: true, readOnly: true }],
		['editable: false', { editable: false }],
		[
			'capabilities.edit: false',
			{ editable: true, customization: { capabilities: { edit: false } } },
		],
	])('offers no editing menu with %s', (_name, options) => {
		const deck = mountDeck(options);
		expect(deck.rightClick(1)).toBeFalsy();
		expect(deck.menu()).toBeNull();
		// A long-press would open the same menu, so the row does not ask for one.
		expect(deck.row(1).dataset.pptxTouchPress).toBeUndefined();
		expect(deck.pressEnter(1)).toBeTruthy();
		expect(deck.slideCount()).toBe(3);
	});

	it('opens the menu on an editable deck', () => {
		const deck = mountDeck({ editable: true });
		expect(deck.rightClick(1)).toBeTruthy();
		expect(deck.menu()).not.toBeNull();
		expect(deck.row(1).dataset.pptxTouchPress).toBe('menu');
	});

	it('follows a live change of the edit right and closes an open menu', () => {
		const deck = mountDeck({ editable: true });
		deck.rightClick(1);
		deck.viewer.setCapability('edit', false);
		expect(deck.menu()).toBeNull();
		expect(deck.row(1).dataset.pptxTouchPress).toBeUndefined();
		deck.rightClick(1);
		expect(deck.menu()).toBeNull();
		deck.viewer.setCapability('edit', undefined);
		deck.rightClick(1);
		expect(deck.menu()).not.toBeNull();
	});
});
