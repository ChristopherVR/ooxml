import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, expect, test, vi } from 'vitest';

import { PptxViewer } from './PptxViewer';

const slide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
const annotationLayer = '[data-pptx-annotation-overlay]';
let viewer: PptxViewer | undefined;

afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

test('one local ink layer follows the active presenter or slide-show surface', async () => {
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = new PptxViewer(host);
	viewer = mounted;
	mounted.store.set({ slides: [slide] });
	await mounted.enterPresentation();
	mounted.openPresenterView();
	mounted.updatePresenterSnapshot({
		pointer: { tool: 'pen', color: '#ef4444', x: 0, y: 0 },
	});

	const pane = host.querySelector('[data-pptx-presenter-slide]');
	const overlay = pane?.querySelector<SVGSVGElement>(annotationLayer);

	expect(overlay).toBeDefined();

	if (!overlay) {
		throw new Error('No annotation overlay in presenter pane');
	}
	vi.spyOn(overlay, 'getBoundingClientRect').mockReturnValue({
		x: 0,
		y: 0,
		left: 0,
		top: 0,
		right: 100,
		bottom: 100,
		width: 100,
		height: 100,
		toJSON: () => ({}),
	});

	for (const [type, point] of [
		['pointerdown', 20],
		['pointermove', 70],
		['pointerup', 70],
	] as const) {
		overlay.dispatchEvent(new PointerEvent(type, { clientX: point, clientY: point, pointerId: 1 }));
	}

	expect(host.querySelectorAll(annotationLayer)).toHaveLength(1);
	expect(overlay.querySelectorAll('path')).toHaveLength(1);
	expect(host.querySelectorAll('polyline')).toHaveLength(0);
	expect(mounted.getPresenterSnapshot().inkStrokes).toHaveLength(1);

	mounted.togglePresenterView();

	expect(overlay.isConnected).toBeFalsy();
	expect(host.querySelectorAll(annotationLayer)).toHaveLength(1);
	expect(host.querySelectorAll(`${annotationLayer} path`)).toHaveLength(1);

	mounted.updatePresenterSnapshot({ pointer: { tool: 'none', color: '#ef4444', x: 0, y: 0 } });

	expect(host.querySelector<SVGSVGElement>(annotationLayer)?.style.pointerEvents).toBe('none');
	expect(host.querySelectorAll(`${annotationLayer} path`)).toHaveLength(1);
});
