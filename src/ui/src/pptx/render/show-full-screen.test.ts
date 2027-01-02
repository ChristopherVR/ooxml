// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { fillsScreen } from './show-full-screen';

const fill = (target: Document | ShadowRoot, value: Element | null) =>
	Object.defineProperty(target, 'fullscreenElement', { configurable: true, value });

afterEach(() => {
	Reflect.deleteProperty(document, 'fullscreenElement');
	document.body.replaceChildren();
});

describe('whether a show fills the screen', () => {
	const show = (parent: Node = document.body) => {
		const root = document.createElement('div');
		const video = document.createElement('video');
		root.append(video);
		parent.appendChild(root);
		return { root, video };
	};

	it('is so for its own element, and for a video over it while it did', () => {
		const { root, video } = show();
		// A browser without full screen lacks the property.
		expect(fillsScreen(root, true)).toBe(false);
		expect(fillsScreen(undefined, true)).toBe(false);
		fill(document, root);
		expect(fillsScreen(root)).toBe(true);
		fill(document, video);
		expect(fillsScreen(root)).toBe(false);
		expect(fillsScreen(root, true)).toBe(true);
		for (const other of [document.documentElement, document.body, null]) {
			fill(document, other);
			expect(fillsScreen(root, true)).toBe(false);
		}
	});

	it('is read from the shadow root the show is in', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const tree = host.attachShadow({ mode: 'open' });
		const { root } = show(tree);
		fill(document, host);
		fill(tree, root);
		expect(fillsScreen(root)).toBe(true);
		fill(tree, null);
		expect(fillsScreen(root, true)).toBe(false);
	});
});
