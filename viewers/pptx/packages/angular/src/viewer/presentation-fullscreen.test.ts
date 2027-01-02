/**
 * Unit tests for the DOM-only Fullscreen API helpers used by
 * `PresentationOverlayComponent`. `happy-dom` (this package's vitest
 * environment) does not implement `requestFullscreen`/`exitFullscreen`, so
 * every scenario mocks them explicitly, including "unsupported browser"
 * (mirrors iOS Safari's partial support) by simply omitting the method.
 */
import { describe, expect, it, vi } from 'vitest';

import {
	exitPresentationFullscreen,
	requestPresentationFullscreen,
} from './presentation-fullscreen';

// ---------------------------------------------------------------------------
// requestPresentationFullscreen
// ---------------------------------------------------------------------------

describe('requestPresentationFullscreen', () => {
	it('calls requestFullscreen on the element when the API is available', () => {
		const requestFullscreen = vi.fn().mockResolvedValue(undefined);
		const el = { requestFullscreen } as unknown as HTMLElement;

		requestPresentationFullscreen(el);

		expect(requestFullscreen).toHaveBeenCalledOnce();
	});

	it('does nothing when passed a null/undefined element', () => {
		expect(() => requestPresentationFullscreen(null)).not.toThrow();
		expect(() => requestPresentationFullscreen(undefined)).not.toThrow();
	});

	it('does nothing when the element has no requestFullscreen (unsupported browser)', () => {
		const el = {} as HTMLElement;
		expect(() => requestPresentationFullscreen(el)).not.toThrow();
	});

	it('swallows a rejected requestFullscreen promise (denied / no active user gesture)', async () => {
		const requestFullscreen = vi.fn().mockRejectedValue(new Error('denied'));
		const el = { requestFullscreen } as unknown as HTMLElement;

		expect(() => requestPresentationFullscreen(el)).not.toThrow();
		// Let the rejected promise's .catch() microtask flush.
		await Promise.resolve();
		await Promise.resolve();
	});

	it('swallows a synchronous throw from requestFullscreen', () => {
		const requestFullscreen = vi.fn(() => {
			throw new Error('synchronous failure');
		});
		const el = { requestFullscreen } as unknown as HTMLElement;

		expect(() => requestPresentationFullscreen(el)).not.toThrow();
	});
});

// ---------------------------------------------------------------------------
// exitPresentationFullscreen
// ---------------------------------------------------------------------------

describe('exitPresentationFullscreen', () => {
	/** The show in a document where `full` fills the screen. */
	function show(full: 'show' | 'page' | 'video' | undefined, exitFullscreen?: () => unknown) {
		const doc = document.implementation.createHTMLDocument();
		const root = doc.createElement('div');
		const video = doc.createElement('video');
		root.append(video);
		doc.body.append(root);
		const elements = { show: root, page: doc.documentElement, video };
		Object.defineProperties(doc, {
			fullscreenElement: { value: full ? elements[full] : null },
			exitFullscreen: { value: exitFullscreen },
		});
		return root;
	}

	it.each([
		['show', 1],
		['video', 1],
		['page', 0],
		[undefined, 0],
	] as const)('leaves the full screen of the show only: %s', (full, calls) => {
		const exitFullscreen = vi.fn().mockResolvedValue(undefined);
		exitPresentationFullscreen(show(full, exitFullscreen));
		expect(exitFullscreen).toHaveBeenCalledTimes(calls);
	});

	it('does nothing without an element or the API', () => {
		expect(() => exitPresentationFullscreen(null)).not.toThrow();
		expect(() => exitPresentationFullscreen(undefined)).not.toThrow();
		expect(() => exitPresentationFullscreen(show('show'))).not.toThrow();
	});

	it('swallows a rejection and a synchronous throw', async () => {
		const rejects = vi.fn().mockRejectedValue(new Error('failed'));
		const throws = vi.fn(() => {
			throw new Error('synchronous failure');
		});
		expect(() => exitPresentationFullscreen(show('show', rejects))).not.toThrow();
		expect(() => exitPresentationFullscreen(show('show', throws))).not.toThrow();
		await Promise.resolve();
		await Promise.resolve();
		expect(rejects).toHaveBeenCalledOnce();
		expect(throws).toHaveBeenCalledOnce();
	});
});
