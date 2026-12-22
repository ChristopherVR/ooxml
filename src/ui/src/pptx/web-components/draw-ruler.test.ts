// @vitest-environment happy-dom
import type { PptxSlide } from 'ooxml-core/pptx';
import { expect, it, vi } from 'vitest';

import { attachDrawCanvas } from '../render/draw-canvas';
import { drawRulerFor } from './draw-ruler';

it('stays on its place on the slide when a stage that is laid out zoomed is resized', () => {
	const root = document.createElement('div');
	root.dataset.pptxThemeRoot = '';
	root.innerHTML =
		'<div data-pptx-viewport><div aria-roledescription="slide" data-pptx-slide-width="1280" data-pptx-slide-height="720"></div></div>';
	document.body.append(root);
	const stage = root.querySelector<HTMLElement>('[aria-roledescription="slide"]')!;
	let zoom = 0.5;
	Object.defineProperties(stage, {
		offsetWidth: { get: () => 1280 * zoom },
		offsetHeight: { get: () => 720 * zoom },
	});
	const slide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
	const detach = attachDrawCanvas(root, { getSlide: () => slide, replaceElements: vi.fn() });
	const ruler = drawRulerFor(root);
	try {
		ruler.set(true, 0);
		const svg = stage.querySelector<SVGSVGElement>('[data-pptx-draw-ruler]')!;
		svg.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight' }));
		const place = svg.querySelector('path')!.getAttribute('d');
		expect(svg.getAttribute('viewBox')).toBe('0 0 1280 720');
		expect(place).toBe(`M${650 - 720 * 0.43} 360 L${650 + 720 * 0.43} 360`);
		zoom = 0.8;
		ruler.set(true, 0);
		expect(svg.querySelector('path')!.getAttribute('d')).toBe(place);
	} finally {
		ruler.set(false, 0);
		detach();
		root.remove();
	}
});
