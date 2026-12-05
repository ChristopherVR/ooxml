// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { placePopover } from './top-layer';

afterEach(() => document.body.replaceChildren());

/** A fixed popover `height` tall in a window `windowHeight` tall (jsdom has no layout). */
function popover(height: number, windowHeight: number) {
	const pop = document.createElement('div');
	document.body.append(pop);
	Object.defineProperty(window, 'innerHeight', { configurable: true, value: windowHeight });
	Object.defineProperty(pop, 'offsetHeight', {
		get: () => Math.min(height, parseFloat(pop.style.maxHeight) || Infinity),
	});
	Object.defineProperty(pop, 'offsetWidth', { get: () => 100 });
	return pop;
}

describe('placePopover', () => {
	it('opens under the anchor when it fits', () => {
		const pop = popover(200, 680);
		placePopover(pop, new DOMRect(50, 100, 40, 20));
		expect(pop.style.top).toBe('122px');
		expect(pop.style.left).toBe('50px');
		expect(pop.style.maxHeight).toBe('');
	});

	it('caps a tall popover to the room under the anchor and lets it scroll', () => {
		const pop = popover(900, 680);
		placePopover(pop, new DOMRect(50, 100, 40, 20));
		expect(pop.style.top).toBe('122px');
		expect(pop.style.maxHeight).toBe(`${680 - 120 - 2 - 8}px`);
		expect(pop.style.overflowY).toBe('auto');
	});

	it('flips above an anchor low in the window when there is more room there', () => {
		const pop = popover(300, 680);
		placePopover(pop, new DOMRect(50, 500, 40, 20));
		expect(pop.style.maxHeight).toBe('');
		expect(pop.style.top).toBe(`${500 - 2 - 300}px`);
	});

	it('ends at the anchor right edge when asked and stays in the window', () => {
		const pop = popover(100, 680);
		placePopover(pop, new DOMRect(300, 100, 40, 20), 'end');
		expect(pop.style.left).toBe('240px');
		placePopover(pop, new DOMRect(window.innerWidth - 20, 100, 10, 20));
		expect(pop.style.left).toBe(`${window.innerWidth - 108}px`);
	});
});
