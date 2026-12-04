/**
 * The chrome sheet selects panes and wrappers by state attributes instead of `:has()` (which
 * restyled the editor on every slide switch); the viewer keeps those attributes current while it
 * lives and stops when it is destroyed.
 */
import { afterEach, expect, test } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewerInstance } from './types';

let viewer: PptxViewerInstance | undefined;
afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

const flush = () =>
	new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});

test('marks a task pane docked in the body and clears it when the pane closes', async () => {
	const container = document.createElement('div');
	document.body.append(container);
	viewer = createPptxViewer(container);
	const body = container.querySelector<HTMLElement>('[data-pptx-chrome="body"]')!;
	const pane = document.createElement('div');
	pane.setAttribute('data-pptx-selection-pane', '');
	body.append(pane);
	await flush();
	expect(body.getAttribute('data-pptx-task-pane')).toBe('open selection');
	expect(pane.getAttribute('data-pptx-body-slot')).toBe('pane selection');
	pane.remove();
	await flush();
	expect(body.hasAttribute('data-pptx-task-pane')).toBe(false);
});
