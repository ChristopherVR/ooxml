// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { createPictureRemoval } from './picture-removal';

it('draws the marking buttons with the shared tokens and shows which one is pressed', () => {
	const surface = createPictureRemoval({
		doc: document,
		strings: {
			picturePreview: 'Preview',
			markKeep: 'Keep',
			markRemove: 'Remove',
			markInstructions: 'Drag',
			markLimit: 'Limit',
		},
		signal: new AbortController().signal,
		remove: () => Promise.reject(new Error('not used')),
		ready() {},
		status() {},
		fail() {},
	});
	const [options] = surface.nodes;
	document.body.append(options);
	const [keep, remove] = options.querySelectorAll('button');
	expect(getComputedStyle(keep!).minHeight).toBe('30px');
	expect(options.querySelector('style')!.textContent).toContain('forced-colors');
	remove!.click();
	expect([keep, remove].map((button) => button!.getAttribute('aria-pressed'))).toEqual([
		'false',
		'true',
	]);
	options.remove();
});
