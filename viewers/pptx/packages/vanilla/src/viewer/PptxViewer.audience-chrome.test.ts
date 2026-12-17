import { afterEach, describe, expect, it } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';

/**
 * Issue #1138: an audience display mirrors the presenter, so it mounts no show
 * toolbar or touch controls, its end screen does not offer "click to exit" and
 * ignores a click, and its root carries the audience class and attribute.
 */
let active: PptxViewer[] = [];

async function deck(): Promise<Uint8Array> {
	const { PptxHandler } = await import('pptx-viewer-core');
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

async function mount(): Promise<PptxViewer> {
	const container = document.createElement('div');
	document.body.appendChild(container);
	const viewer = createPptxViewer(container) as PptxViewer;
	active.push(viewer);
	await viewer.loadFile(await deck());
	return viewer;
}

function root(viewer: PptxViewer): HTMLElement {
	return (viewer as unknown as { lifecycle: { chrome: { root: HTMLElement } } }).lifecycle.chrome
		.root;
}

afterEach(async () => {
	for (const viewer of active) {
		viewer.destroy();
	}
	active = [];
	document.body.replaceChildren();
	window.history.replaceState(null, '', window.location.pathname);
	await new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});
});

describe('PptxViewer slide-show chrome by role', () => {
	it('mounts the show controls and an exiting end screen in an ordinary show', async () => {
		const viewer = await mount();
		const el = root(viewer);
		expect(el.classList.contains('pptx-audience')).toBeFalsy();
		expect(el.hasAttribute('data-pptx-audience')).toBeFalsy();
		expect(el.querySelector('.pptxv-present-toolbar-wrap')).not.toBeNull();
		viewer.store.set({ presenting: true, endOfShow: true });
		const end = el.querySelector<HTMLButtonElement>('[data-pptx-end-of-show]');
		expect(end?.textContent).toBe('End of slide show, click to exit.');
		expect(end?.disabled).toBeFalsy();
	});

	it('mirrors only in an audience display: no show controls, no "click to exit" (#1138)', async () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=audience-test');
		const viewer = await mount();
		const el = root(viewer);
		expect(el.classList.contains('pptx-audience')).toBeTruthy();
		expect(el.classList.contains('pptxv-audience')).toBeTruthy();
		expect(el.hasAttribute('data-pptx-audience')).toBeTruthy();
		expect(el.querySelector('.pptxv-present-toolbar-wrap')).toBeNull();
		expect(el.querySelector('pptx-ui-present-toolbar')).toBeNull();

		viewer.store.set({ presenting: true, currentSlide: 1, endOfShow: true });
		const end = el.querySelector<HTMLButtonElement>('[data-pptx-end-of-show]');
		expect(end?.textContent).toBe('End of slide show.');
		expect(end?.disabled).toBeTruthy();
		end?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
		// The click neither ended the show nor left the end screen.
		expect(viewer.store.get().presenting).toBeTruthy();
		expect(viewer.store.get().endOfShow).toBeTruthy();
	});

	it('ignores a click on the slide in an audience display', async () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=audience-test');
		const viewer = await mount();
		const el = root(viewer);
		viewer.store.set({ presenting: true, currentSlide: 0, endOfShow: false });
		const stage = el.querySelector('.pptxv-stage');
		expect(stage).not.toBeNull();
		stage?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
		await new Promise<void>((resolve) => {
			setTimeout(resolve, 0);
		});
		expect(viewer.store.get().currentSlide).toBe(0);
	});
});
