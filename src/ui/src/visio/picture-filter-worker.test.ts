import { afterEach, expect, it, vi } from 'vitest';
import { manyScanJpeg } from '../../../core/test-support/many-scan-jpeg';
import { filterPicture, type PictureFilterRequest } from './picture-filter-worker';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

afterEach(() => vi.unstubAllGlobals());

/** The browser's decoder and encoder for a picture of one pixel; `encoded` is what is asked of it. */
function stubBrowser() {
	const encoded: unknown[] = [];
	const decode = vi.fn(async () => ({ width: 1, height: 1, close() {} }));
	vi.stubGlobal('createImageBitmap', decode);
	vi.stubGlobal(
		'OffscreenCanvas',
		class {
			getContext = () => ({
				drawImage() {},
				putImageData() {},
				getImageData: () => ({ data: new Uint8ClampedArray([1, 2, 3, 255]) }),
			});
			async convertToBlob(options: { quality?: number }) {
				encoded.push(options);
				return new Blob([new Uint8Array(100 * (options.quality ?? 1))]);
			}
		},
	);
	return { decode, encoded };
}
const request = (over: Partial<PictureFilterRequest>): PictureFilterRequest => ({
	...(rasterFixture('image/jpeg') as PictureFilterRequest),
	filter: { blur: 0, sharpen: 1, denoise: 0 },
	...over,
});

it('refuses a photo with too many scans before it is decoded', async () => {
	const { decode } = stubBrowser();
	const size = { pixelWidth: 1600, pixelHeight: 1248 };
	const bytes = (scans: number) => manyScanJpeg(size.pixelWidth, size.pixelHeight, scans);
	expect(await filterPicture(request({ ...size, bytes: bytes(1000) }))).toBeNull();
	expect(decode).not.toHaveBeenCalled();
	expect(await filterPicture(request({ ...size, bytes: bytes(10) }))).not.toBeNull();
	expect(decode).toHaveBeenCalledOnce();
});

it('keeps the colours of a photo in full, with a smaller form beside it', async () => {
	const { encoded } = stubBrowser();
	const photo = await filterPicture(request({}));
	expect(encoded).toEqual([
		{ type: 'image/jpeg', quality: 1 },
		{ type: 'image/jpeg', quality: 0.95 },
	]);
	expect([photo!.bytes.length, photo!.smaller!.length]).toEqual([100, 95]);
	const png = await filterPicture(request(rasterFixture() as Partial<PictureFilterRequest>));
	expect(encoded.slice(2)).toEqual([{ type: 'image/png' }]);
	expect(png).not.toHaveProperty('smaller');
});
