// @vitest-environment happy-dom
import { afterEach, expect, it, vi } from 'vitest';

import { createProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { attachProgressiveChrome } from './progressive-chrome';

afterEach(() => document.body.replaceChildren());

const turns = async (count = 20) => {
	for (let turn = 0; turn < count; turn++) {
		await new Promise((resolve) => setTimeout(resolve, 0));
	}
};

function attach() {
	const root = document.createElement('div');
	document.body.append(root);
	const controller = createProgressiveDeckController(48);
	const detach = attachProgressiveChrome(
		root,
		controller,
		(key) => key,
		async () => undefined,
	);
	return { root, controller, detach, line: () => root.querySelector('[data-pptx-loading-slides]') };
}

it('rests while the viewer is out of the page, and is still there when it comes back', async () => {
	const { root, controller, line } = attach();
	const append = vi.spyOn(root, 'append');
	root.remove();
	root.append(document.createElement('span'));
	append.mockClear();
	await turns();
	// Each append is a change the observer hears: an answer to one with another never ends.
	expect(append).not.toHaveBeenCalled();
	document.body.append(root);
	expect(line()).not.toBeNull();
	controller.drop();
	expect(line()).toBeNull();
});

it('comes back when the binding swaps the content of its root', async () => {
	const { root, detach, line } = attach();
	root.replaceChildren(document.createElement('main'));
	await turns();
	expect(line()?.parentNode).toBe(root);
	detach();
	expect(line()).toBeNull();
});
