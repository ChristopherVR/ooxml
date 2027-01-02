/**
 * Unit tests for the DOM-only Fullscreen API helpers used by
 * `PresentationOverlayComponent`. `happy-dom` (this package's vitest
 * environment) does not implement `requestFullscreen`, so
 * every scenario mocks them explicitly, including "unsupported browser"
 * (mirrors iOS Safari's partial support) by simply omitting the method.
 */
import { describe, expect, it, vi } from 'vitest';

import { requestPresentationFullscreen } from './presentation-fullscreen';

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
