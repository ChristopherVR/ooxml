import { afterEach, describe, expect, it, vi } from 'vitest';
import { localPictureBlob } from './picture-worker-client';

const ONE_PIXEL_PNG_B64 =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aU68AAAAASUVORK5CYII=';

describe('localPictureBlob', () => {
	afterEach(() => {
		vi.restoreAllMocks();
	});

	it('decodes base64 PNG and JPEG data URLs locally without calling fetch', async () => {
		const fetchSpy = vi.spyOn(globalThis, 'fetch');
		const blob = await localPictureBlob(
			`data:image/png;base64,${ONE_PIXEL_PNG_B64}`,
			new AbortController().signal,
		);
		expect(fetchSpy).not.toHaveBeenCalled();
		expect(blob.type).toBe('image/png');
		expect(blob.size).toBeGreaterThan(0);
	});

	it('rejects remote, SVG, and malformed URLs without calling fetch', async () => {
		const fetchSpy = vi.spyOn(globalThis, 'fetch');
		const signal = new AbortController().signal;
		for (const bad of [
			'https://example.test/image.png',
			'http://example.test/image.jpg',
			'file:///etc/passwd',
			'data:image/svg+xml;base64,PHN2Zy8+',
			'blob:not a valid url',
		]) {
			await expect(localPictureBlob(bad, signal)).rejects.toThrow(
				'Picture source is not a local raster',
			);
		}
		expect(fetchSpy).not.toHaveBeenCalled();
	});

	it('fetches a valid blob: URL and enforces the abort signal', async () => {
		const payload = new Blob([new Uint8Array([1, 2, 3])], { type: 'image/png' });
		const fetchSpy = vi
			.spyOn(globalThis, 'fetch')
			.mockResolvedValue(new Response(payload, { status: 200 }));
		const blob = await localPictureBlob(
			'blob:null/12345678-1234-1234-1234-1234567890ab',
			new AbortController().signal,
		);
		expect(fetchSpy).toHaveBeenCalledOnce();
		expect(blob.size).toBe(3);

		const aborted = new AbortController();
		aborted.abort(new Error('cancelled'));
		await expect(
			localPictureBlob(`data:image/png;base64,${ONE_PIXEL_PNG_B64}`, aborted.signal),
		).rejects.toThrow('cancelled');
	});
});
