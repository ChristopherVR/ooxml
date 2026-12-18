import { afterEach, describe, expect, it } from 'vitest';

import { buildViewerCss } from './css';

/**
 * A running show must never scroll sideways. The viewer root is `overflow: hidden`
 * while editing, which is still a scroll container: when the show toolbar was wider
 * than a phone, focusing its Presenter View button scrolled the whole show off the
 * left edge. Presenting switches the root to `clip`, which cannot scroll.
 */
describe('slide show root overflow', () => {
	const mounted: Element[] = [];
	afterEach(() => {
		for (const node of mounted.splice(0)) {
			node.remove();
		}
	});

	function root(className: string): HTMLElement {
		const style = document.createElement('style');
		style.textContent = buildViewerCss();
		const node = document.createElement('div');
		node.className = className;
		document.head.append(style);
		document.body.append(node);
		mounted.push(style, node);
		return node;
	}

	it('clips, rather than scrolls, while presenting', () => {
		expect(getComputedStyle(root('pptxv pptxv-presenting')).overflow).toBe('clip');
	});

	it('keeps the editing root as it was', () => {
		expect(getComputedStyle(root('pptxv')).overflow).toBe('hidden');
	});
});
