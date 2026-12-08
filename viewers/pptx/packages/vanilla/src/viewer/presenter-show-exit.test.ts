import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, expect, test } from 'vitest';

import { PptxViewer } from './PptxViewer';

const slide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
let viewer: PptxViewer | undefined;

afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

test('removes the presenter console on show exit and can open another show', async () => {
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = new PptxViewer(host);
	viewer = mounted;
	mounted.store.set({ slides: [slide] });

	mounted.openPresenterView();
	const consoleSlide = '[data-pptx-presenter-slide]';

	expect(host.querySelector(consoleSlide)).not.toBeNull();
	expect(host.querySelector('[data-pptx-presenting]')).not.toBeNull();

	await mounted.exitPresentation();

	expect(host.querySelector('[data-pptx-presenting]')).toBeNull();
	expect(host.querySelector(consoleSlide)).toBeNull();

	mounted.openPresenterView();

	expect(host.querySelector(consoleSlide)).not.toBeNull();

	mounted.togglePresenterView();

	expect(host.querySelector(consoleSlide)).toBeNull();
	expect(host.querySelector('[data-pptx-presenting]')).not.toBeNull();

	await mounted.exitPresentation();
});
