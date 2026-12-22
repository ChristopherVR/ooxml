// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import './viewer-element';

afterEach(() => {
	document.body.replaceChildren();
});

it('gains no attribute before it is on the page, as the DOM demands of a new element', () => {
	const viewer = document.createElement('visio-viewer');
	expect(viewer.shadowRoot).not.toBeNull();
	expect(viewer.getAttributeNames()).toEqual([]);

	viewer.setAttribute('locale', 'ja');
	document.body.append(viewer);
	expect(viewer.dataset.officeLanguage).toBe('ja');

	viewer.setAttribute('locale', 'ko');
	expect(viewer.dataset.officeLanguage).toBe('ko');
});
