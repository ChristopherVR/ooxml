// @vitest-environment happy-dom
/** The rail follows the current slide, and stays where the user scrolled it when the deck changes. */
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { SlidesPaneSidebar } from './SlidesPaneSidebar';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let host: HTMLDivElement;
let root: Root;

function render(slides: PptxSlide[], activeSlideIndex: number): void {
	act(() =>
		root.render(
			<SlidesPaneSidebar
				slides={slides}
				templateElementsBySlideId={{}}
				activeSlideIndex={activeSlideIndex}
				canvasSize={{ width: 960, height: 540 }}
				sectionGroups={[
					{
						id: 'default',
						label: 'Slides',
						slideIndexes: slides.map((_, index) => index),
					},
				]}
				isOpen
				canEdit={false}
				onSelectSlide={vi.fn()}
				onSlideContextMenu={vi.fn()}
				onMoveSlide={vi.fn()}
				onAddSlide={vi.fn()}
				onAddSlideAfter={vi.fn()}
				onDuplicateSlides={vi.fn()}
				onDeleteSlides={vi.fn()}
				onHideSlides={vi.fn()}
				onOpenLayoutForSlide={vi.fn()}
				onCollapse={vi.fn()}
			/>,
		),
	);
}

const deck = (length = 80): PptxSlide[] =>
	Array.from({ length }, (_, index) => ({
		id: `slide-${index}`,
		rId: `rId${index}`,
		slideNumber: index + 1,
		elements: [],
	}));

beforeEach(() => {
	host = document.createElement('div');
	document.body.append(host);
	root = createRoot(host);
});

afterEach(() => {
	act(() => root.unmount());
	host.remove();
});

describe('slides pane scrolling', () => {
	it('moves for a new current slide, not for a change of the slides', () => {
		render(deck(), 0);
		const list = host.querySelector<HTMLElement>('[data-pptx-chrome="slide-list"]')!;
		list.scrollTop = 2500;
		render(deck(), 0);
		expect(list.scrollTop).toBe(2500);
		render(deck(), 1);
		expect(list.scrollTop).toBeLessThan(200);
	});

	it('stays put when the rest of a long deck arrives', () => {
		render(deck(20), 0);
		const list = host.querySelector<HTMLElement>('[data-pptx-chrome="slide-list"]')!;
		list.scrollTop = 1500;
		render(deck(), 0);
		expect(list.scrollTop).toBe(1500);
	});
});
