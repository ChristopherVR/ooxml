// @vitest-environment happy-dom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { afterFullScreen, fillsScreen } from './show-full-screen';

const fill = (target: Document | ShadowRoot, value: Element | null) =>
	Object.defineProperty(target, 'fullscreenElement', { configurable: true, value });

afterEach(() => {
	Reflect.deleteProperty(document, 'fullscreenElement');
	Reflect.deleteProperty(document, 'exitFullscreen');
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

describe('what follows the full screen of a show', () => {
	it('waits until the show and the video over it left, and the page has it again', async () => {
		const root = document.createElement('div');
		const video = document.createElement('video');
		root.append(video);
		document.body.append(root);
		const full: Element[] = [document.documentElement, root, video];
		Object.defineProperties(document, {
			fullscreenElement: { configurable: true, get: () => full.at(-1) ?? null },
			exitFullscreen: { configurable: true, value: async () => void full.pop() },
		});
		const then = vi.fn(() => expect(document.fullscreenElement).toBe(document.documentElement));
		afterFullScreen(root, then);
		expect(then).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(then).toHaveBeenCalledOnce());
		// The page alone: nothing to wait for.
		afterFullScreen(root, then);
		expect(then).toHaveBeenCalledTimes(2);
		expect(full).toHaveLength(1);
	});

	it('comes also when the browser does not let go, or cannot', async () => {
		const root = document.createElement('div');
		document.body.append(root);
		fill(document, root);
		const then = vi.fn();
		// No `exitFullscreen` at all.
		afterFullScreen(root, then);
		await vi.waitFor(() => expect(then).toHaveBeenCalledOnce());
		const exitFullscreen = vi.fn(async () => undefined);
		Object.defineProperty(document, 'exitFullscreen', {
			configurable: true,
			value: exitFullscreen,
		});
		afterFullScreen(root, then);
		await vi.waitFor(() => expect(then).toHaveBeenCalledTimes(2));
		expect(exitFullscreen).toHaveBeenCalledTimes(5);
	});
});
