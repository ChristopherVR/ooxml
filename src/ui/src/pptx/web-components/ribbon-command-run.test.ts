// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { runRibbonControl } from './ribbon-command-run';

afterEach(() => document.body.replaceChildren());

describe('runRibbonControl', () => {
	it('leaves a host command to the host', () => {
		expect(runRibbonControl(document, 'format.bold')).toBe(false);
	});

	it('presses the control once its tab is drawn, inside its shadow root', async () => {
		const root = document.createElement('div');
		document.body.append(root);
		expect(runRibbonControl(root, 'ribbon:home.slides.layout')).toBe(true);
		// The binding draws the tab a frame later.
		const control = document.createElement('span');
		control.dataset.ribbonControl = 'home.slides.layout';
		const button = control
			.attachShadow({ mode: 'open' })
			.appendChild(document.createElement('button'));
		const click = vi.fn();
		button.addEventListener('click', click);
		root.append(control);
		await vi.waitFor(() => expect(click).toHaveBeenCalledOnce());
	});

	it('picks a gallery tile that is drawn after its gallery, and says when there is none', async () => {
		const root = document.createElement('div');
		root.innerHTML = '<div data-ribbon-control="design.themes.gallery"></div>';
		document.body.append(root);
		const pressed = vi.fn();
		runRibbonControl(root, 'ribbon:design.themes.gallery', { item: 'facet', pressed });
		const tile = document.createElement('button');
		tile.dataset.galleryItem = 'facet';
		const click = vi.fn();
		tile.addEventListener('click', click);
		await new Promise((resolve) => setTimeout(resolve, 30));
		root.firstElementChild!.append(tile);
		await vi.waitFor(() => expect(pressed).toHaveBeenCalledExactlyOnceWith(true));
		expect(click).toHaveBeenCalledOnce();

		const missing = vi.fn();
		runRibbonControl(root, 'ribbon:design.themes.gallery', { item: 'ion', pressed: missing });
		await vi.waitFor(() => expect(missing).toHaveBeenCalledExactlyOnceWith(false), 4000);
	});

	it('presses nothing once it has been taken back', async () => {
		const root = document.createElement('div');
		document.body.append(root);
		const abort = new AbortController();
		runRibbonControl(root, 'ribbon:design.customize.slideSize', { signal: abort.signal });
		abort.abort();
		const button = document.createElement('button');
		button.dataset.ribbonControl = 'design.customize.slideSize';
		const click = vi.fn();
		button.addEventListener('click', click);
		root.append(button);
		await new Promise((resolve) => setTimeout(resolve, 60));
		expect(click).not.toHaveBeenCalled();
	});

	it('opens a collapsed group before pressing its control', async () => {
		const root = document.createElement('div');
		root.innerHTML = `<div data-ribbon-group="view.zoom" data-collapsed>
			<button data-pptx-chrome="ribbon-collapse">Zoom</button>
			<div><button data-ribbon-control="view.zoom.fitToWindow">Fit</button></div></div>`;
		document.body.append(root);
		const order: string[] = [];
		root.querySelector('[data-pptx-chrome]')!.addEventListener('click', () => order.push('face'));
		root
			.querySelector('[data-ribbon-control]')!
			.addEventListener('click', () => order.push('control'));
		runRibbonControl(root, 'ribbon:view.zoom.fitToWindow');
		await vi.waitFor(() => expect(order).toStrictEqual(['face', 'control']));
	});
});
