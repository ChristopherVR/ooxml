import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, test } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewerInstance } from './types';

let viewer: PptxViewerInstance | undefined;

afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

test('keeps the format row hidden without turning off editing or presentation', async () => {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	const container = document.createElement('div');
	document.body.append(container);

	viewer = createPptxViewer(container, { editable: true, showFormatToolbar: false });
	await viewer.loadFile(bytes);

	const visibleFormatRow = () =>
		container.querySelector(
			'[data-pptx-chrome="ribbon-content"]:not([hidden]) [data-pptx-chrome="font-controls"]',
		);

	expect(container.querySelector('[data-pptx-viewport]')).not.toBeNull();
	expect(container.querySelector('.pptxv-present-main')).not.toBeNull();
	expect(visibleFormatRow()).toBeNull();

	viewer.setEditable(false);
	viewer.setEditable(true);

	expect(visibleFormatRow()).toBeNull();
	expect(viewer.getSlideCount()).toBe(1);

	container
		.querySelector<HTMLButtonElement>('[data-pptx-chrome="slide-footer"]:not([hidden]) > button')!
		.click();

	expect(viewer.getSlideCount()).toBe(2);

	await viewer.enterPresentation();

	expect(container.querySelector('.pptxv-presenting')).not.toBeNull();

	await viewer.exitPresentation();

	expect(container.querySelector('.pptxv-presenting')).toBeNull();
	expect(visibleFormatRow()).toBeNull();

	viewer.setShowToolbar(false);
	viewer.setShowToolbar(true);

	expect(visibleFormatRow()).toBeNull();
});

test('shows the Home formatting controls by default', () => {
	const container = document.createElement('div');
	document.body.append(container);
	viewer = createPptxViewer(container, { editable: true });

	expect(
		container.querySelector(
			'[data-pptx-chrome="ribbon-content"]:not([hidden]) [data-pptx-chrome="font-controls"]',
		),
	).not.toBeNull();
});
