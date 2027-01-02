import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, it } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewerInstance } from './types';

let viewer: PptxViewerInstance | undefined;
afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
	localStorage.clear();
});

it('keeps the layers of remote cursors and selections through a redraw of the stage', async () => {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	const host = document.body.appendChild(document.createElement('div'));
	viewer = createPptxViewer(host, { editable: true });
	await viewer.loadFile(bytes);
	const layers = () =>
		host.querySelectorAll('.pptxv-collab-cursors, .pptxv-remote-selections').length;

	// What a layout that arrives in a shared deck does: a redraw that no collaborator took part in.
	(viewer as unknown as { renderer: { renderStage(): void } }).renderer.renderStage();
	expect(layers()).toBe(2);
});
