import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, test } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewerInstance, PptxViewerOptions } from './types';

let viewer: PptxViewerInstance | undefined;

afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

async function mount(options: PptxViewerOptions) {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const bytes = await handler.save(data.slides);
	handler.dispose();

	const container = document.createElement('div');
	document.body.append(container);
	const mounted = createPptxViewer(container, options);
	viewer = mounted;
	await mounted.loadFile(bytes);
	return {
		mounted,
		primary: () => container.querySelector('.pptxv-ribbon-primary')!,
	};
}

test('read-only customized decks expose Present, not edit-only quick actions', async () => {
	const { mounted, primary } = await mount({
		readOnly: true,
		customization: { capabilities: { edit: false }, hiddenPanels: ['inspector'] },
	});

	expect(mounted.getSlideCount()).toBe(1);
	expect(primary().querySelector('.pptxv-present-main:not([disabled])')).not.toBeNull();
	expect(primary().querySelector('.pptxv-show-btn:not([hidden])')).toBeNull();
	expect(primary().querySelector('[aria-label="Toggle inspector panel"]')).toBeNull();
});

test('quick actions follow read-only state and an independently hidden inspector', async () => {
	const { mounted, primary } = await mount({ editable: true });
	const show = () => primary().querySelector('.pptxv-show-btn:not([hidden])');
	const inspector = () =>
		primary().querySelector('[aria-label="Toggle inspector panel"]:not([hidden])');

	expect(show()).not.toBeNull();
	expect(inspector()).not.toBeNull();

	mounted.setReadOnly(true);

	expect(show()).toBeNull();
	expect(inspector()).toBeNull();
	expect(primary().querySelector('.pptxv-present-main:not([disabled])')).not.toBeNull();

	mounted.setReadOnly(false);
	mounted.setEditable(true);

	expect(show()).not.toBeNull();
	expect(inspector()).not.toBeNull();

	mounted.setCustomization({ hiddenPanels: ['inspector'] });

	expect(show()).not.toBeNull();
	expect(inspector()).toBeNull();
});
