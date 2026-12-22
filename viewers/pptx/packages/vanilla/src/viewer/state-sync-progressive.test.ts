/**
 * While a long deck loads, slides arrive in batches. The stage shows one slide, and drawing it
 * again for the others would close a SmartArt node's editor and break a double-click.
 */
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import type { RenderController } from './render-controller';
import { createInitialViewerState } from './state';
import type { ViewerState } from './state';
import { createStateSync } from './state-sync';
import type { ViewerChrome } from './ui';

function harness() {
	const renderStage = vi.fn();
	const requestStageRedraw = vi.fn();
	const update = { update: vi.fn() };
	const sync = createStateSync({
		getChrome: () =>
			({
				setExternalContentBar: vi.fn(),
				presentationTouchControls: update,
				presentationToolbar: update,
			}) as unknown as ViewerChrome,
		renderer: { renderStage, renderThumbnails: vi.fn() } as unknown as RenderController,
		callbacks: {},
		requestStageRedraw,
		externalContentBarInChrome: () => false,
	});
	return { sync, renderStage, requestStageRedraw };
}

const slide = (id: string, elements: unknown[] = []): PptxSlide =>
	({ id, elements: elements as PptxElement[] }) as PptxSlide;

const loading = (first: PptxSlide): ViewerState => ({
	...createInitialViewerState(),
	deckLoading: true,
	slides: [first, slide('pending')],
	templateElementsBySlideId: { a: [] },
});

/** The state once the second slide has arrived. */
const arrived = (before: ViewerState, patch: Partial<ViewerState> = {}): ViewerState => ({
	...before,
	slides: [before.slides[0]!, slide('b')],
	templateElementsBySlideId: { ...before.templateElementsBySlideId, b: [] },
	...patch,
});

describe('the stage while the rest of a deck loads', () => {
	it('stays as it is when only other slides arrive', () => {
		const { sync, renderStage, requestStageRedraw } = harness();
		const before = loading(slide('a'));
		sync(arrived(before), before);
		expect(renderStage).not.toHaveBeenCalled();
		expect(requestStageRedraw).not.toHaveBeenCalled();
	});

	it.each([
		['the slide on it arrives', { slides: [slide('a', [{}]), slide('b')] }],
		['its master shapes arrive', { templateElementsBySlideId: { a: [], b: [] } }],
		['the user zooms', { zoom: 2 }],
	])('is drawn when %s', (_what, patch) => {
		const { sync, renderStage } = harness();
		const before = loading(slide('a'));
		sync(arrived(before, patch), before);
		expect(renderStage).toHaveBeenCalledOnce();
	});

	it.each([
		['a slide zoom', [{ type: 'zoom' }]],
		['a slide zoom in a group', [{ type: 'group', children: [{ type: 'zoom' }] }]],
	])('is drawn for other slides when it shows %s', (_what, elements) => {
		const { sync, renderStage } = harness();
		const before = loading(slide('a', elements));
		sync(arrived(before), before);
		expect(renderStage).toHaveBeenCalledOnce();
	});

	it('waits for the user before it shows the masters of the finished load', () => {
		const { sync, renderStage, requestStageRedraw } = harness();
		const before = loading(slide('a'));
		// The end of a load copies each slide to add its warnings.
		const slides = [{ ...before.slides[0]!, warnings: [] }, slide('b')];
		sync(arrived(before, { slides, deckLoading: false, slideMasters: [] }), before);
		expect(renderStage).not.toHaveBeenCalled();
		expect(requestStageRedraw).toHaveBeenCalledOnce();
	});

	it('is drawn for another slide once the deck has loaded', () => {
		const { sync, renderStage } = harness();
		const before = { ...loading(slide('a')), deckLoading: false };
		sync(arrived(before), before);
		expect(renderStage).toHaveBeenCalledOnce();
	});
});
