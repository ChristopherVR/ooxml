// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { computeColorFilter } from '../export/print-document';
import { EDITOR_VIEW_COLOR_CSS } from './editor-chrome/view-color-css';
import {
	findViewColorRoot,
	getViewColorMode,
	setViewColorMode,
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

	it('filters around the slide, which exports read, and nothing in or around the slide show', () => {
		expect(EDITOR_VIEW_COLOR_CSS).toContain(':has(> [aria-roledescription="slide"])');
		expect(EDITOR_VIEW_COLOR_CSS).toContain(
			':not([data-pptx-presenting], [data-pptx-presenting] *, :has([data-pptx-presenting]))',
		);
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
