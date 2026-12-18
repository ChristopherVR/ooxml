// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { computeColorFilter } from '../export/print-document';
import { EDITOR_VIEW_COLOR_CSS } from './editor-chrome/view-color-css';
import {
	findViewColorRoot,
	getViewColorMode,
	setViewColorMode,
	SLIDE_FRAME_ATTRIBUTE,
	VIEW_COLOR_MODE_ATTRIBUTE,
	viewColorFilter,
} from './view-color-mode';

afterEach(() => document.body.replaceChildren());

describe('View > Color/Grayscale', () => {
	it('uses the print filter, so the view and the printout agree', () => {
		expect(viewColorFilter).toBe(computeColorFilter);
		for (const mode of ['grayscale', 'blackAndWhite'] as const)
			expect(EDITOR_VIEW_COLOR_CSS).toContain(computeColorFilter(mode));
	});

	it('filters the marked element around the slide, never the slide, which exports read', () => {
		expect(EDITOR_VIEW_COLOR_CSS).toContain(`[data-pptx-viewport] [${SLIDE_FRAME_ATTRIBUTE}]`);
		expect(EDITOR_VIEW_COLOR_CSS).not.toMatch(/:has\(|aria-roledescription/);
	});

	it('is a root attribute, colour meaning no attribute', () => {
		const root = document.createElement('div');
		root.innerHTML = '<div><button></button></div><div data-pptx-viewport></div>';
		document.body.append(root);
		const button = root.querySelector('button')!;
		expect(findViewColorRoot(button)).toBe(root);
		expect(getViewColorMode(root)).toBe('color');
		setViewColorMode(root, 'blackAndWhite');
		expect(root.getAttribute(VIEW_COLOR_MODE_ATTRIBUTE)).toBe('blackAndWhite');
		expect(getViewColorMode(root)).toBe('blackAndWhite');
		setViewColorMode(root, 'color');
		expect(root.hasAttribute(VIEW_COLOR_MODE_ATTRIBUTE)).toBe(false);
	});
});
