import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, expect, test, vi } from 'vitest';

import { PptxViewer } from './PptxViewer';

/**
 * On a 412px phone the viewer opens the single-column phone console, and the
 * armed pen and laser draw on the phone's own slide into the presenter session
 * snapshot (the audience display mirrors it).
 */
const slide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
const annotationLayer = '[data-pptx-annotation-overlay]';
let viewer: PptxViewer | undefined;

afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

async function phonePresenter(): Promise<{ host: HTMLElement; mounted: PptxViewer }> {
	vi.stubGlobal('innerWidth', 412);
	vi.stubGlobal('innerHeight', 839);
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = new PptxViewer(host);
	viewer = mounted;
	mounted.store.set({ slides: [slide] });
	await mounted.enterPresentation();
	mounted.openPresenterView();
	return { host, mounted };
}

function overlayIn(host: HTMLElement): SVGSVGElement {
	const pane = host.querySelector('[data-pptx-mpresenter-orientation] [data-pptx-presenter-slide]');
	const overlay = pane?.querySelector<SVGSVGElement>(annotationLayer);
	if (!overlay) {
		throw new Error('No ink layer on the phone console slide');
	}
	vi.spyOn(overlay, 'getBoundingClientRect').mockReturnValue(
		DOMRect.fromRect({ x: 0, y: 0, width: 100, height: 100 }),
	);
	return overlay;
}

test('a 412px phone opens the single-column console instead of the split-screen one', async () => {
	const { host } = await phonePresenter();
	expect(host.querySelector('[data-pptx-mpresenter-orientation="portrait"]')).not.toBeNull();
	expect(host.querySelector('.pptxv-presenter')).toBeNull();
});

test('a pen stroke on the phone slide lands in the presenter snapshot', async () => {
	const { host, mounted } = await phonePresenter();
	mounted.updatePresenterSnapshot({ pointer: { tool: 'pen', color: '#ef4444', x: 0, y: 0 } });
	const overlay = overlayIn(host);
	for (const [type, point] of [
		['pointerdown', 20],
		['pointermove', 70],
		['pointerup', 70],
	] as const) {
		overlay.dispatchEvent(new PointerEvent(type, { clientX: point, clientY: point, pointerId: 1 }));
	}
	expect(mounted.getPresenterSnapshot().inkStrokes).toHaveLength(1);
	expect(overlay.querySelectorAll('path')).toHaveLength(1);
});

test('the laser on the phone slide moves the snapshot pointer and shows its dot', async () => {
	const { host, mounted } = await phonePresenter();
	mounted.updatePresenterSnapshot({ pointer: { tool: 'laser', color: '#ef4444', x: 0, y: 0 } });
	const overlay = overlayIn(host);
	overlay.dispatchEvent(
		new PointerEvent('pointermove', { clientX: 25, clientY: 75, pointerId: 1, buttons: 0 }),
	);
	expect(mounted.getPresenterSnapshot().pointer).toMatchObject({ tool: 'laser', x: 0.25, y: 0.75 });
	const stage = overlay.parentElement!;
	expect(stage.querySelector('[data-pptx-laser]')).not.toBeNull();
});
