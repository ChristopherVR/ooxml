import type { ImagePptxElement } from 'ooxml-core/pptx';
import { readPictureRasterHeader } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { canProcessPictureRaster } from './picture-ribbon-state';
import { localPictureBlob } from './picture-worker-client';

const ONE_PIXEL_PNG_B64 =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aU68AAAAASUVORK5CYII=';

describe('localPictureBlob', () => {
	afterEach(() => {
		vi.restoreAllMocks();
	});

	it('decodes a plain base64 PNG data URL locally without calling fetch', async () => {
		const fetchSpy = vi.spyOn(globalThis, 'fetch');
		const blob = await localPictureBlob(
			`data:image/png;base64,${ONE_PIXEL_PNG_B64}`,
			new AbortController().signal,
		);
		expect(fetchSpy).not.toHaveBeenCalled();
		expect(blob.type).toBe('image/png');
		expect(blob.size).toBeGreaterThan(0);
	});

	it.each([
		['png', ONE_PIXEL_PNG_B64, true],
		['gif', 'R0lGODlhAQABAAAAACwAAAAAAQABAAA=', false],
	] as const)(
		'reads parameterized %s as a local raster with the same edit permissions',
		async (ext, data, editable) => {
			const fetchSpy = vi.spyOn(globalThis, 'fetch');
			const imageData = `DATA:IMAGE/${ext.toUpperCase()};name=pixel.${ext};BASE64,${data}`;
			const picture: ImagePptxElement = {
				type: 'image',
				id: 'picture',
				x: 0,
				y: 0,
				width: 10,
				height: 10,
				imageData,
			};
			expect(canProcessPictureRaster(picture, true)).toBe(true);
			expect(canProcessPictureRaster(picture)).toBe(editable);
			const blob = await localPictureBlob(imageData, new AbortController().signal);
			expect(blob.type).toBe(`image/${ext}`);
			const bytes = await blob.arrayBuffer();
			const editHeader = readPictureRasterHeader(bytes);
			if (editable) expect(editHeader).toEqual({ width: 1, height: 1, type: `image/${ext}` });
			else expect(editHeader).toBeUndefined();
			expect(new Uint8Array(bytes)).toEqual(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));
			expect(fetchSpy).not.toHaveBeenCalled();
		},
	);

	it('rejects remote, SVG, and malformed URLs without calling fetch', async () => {
		const fetchSpy = vi.spyOn(globalThis, 'fetch');
		const signal = new AbortController().signal;
		for (const bad of [
			'https://example.test/image.png',
			'http://example.test/image.jpg',
			'file:///etc/passwd',
			'data:image/svg+xml;name=icon;base64,PHN2Zy8+',
			'data:image/png;base64=1,AAAA',
			'data:image/png;name=icon,AAAA',
			'blob:not a valid url',
		]) {
			await expect(localPictureBlob(bad, signal)).rejects.toThrow(
				'Picture source is not a local raster',
			);
		}
		await expect(localPictureBlob('data:image/png;name=icon;base64,!', signal)).rejects.toThrow();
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
