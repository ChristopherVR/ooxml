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
