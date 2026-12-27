import { afterEach, expect, it, vi } from 'vitest';
import { manyScanJpeg } from '../../../core/test-support/many-scan-jpeg';
import { filterPicture, type PictureFilterRequest } from './picture-filter-worker';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

afterEach(() => vi.unstubAllGlobals());

/** The browser's decoder and encoder for a picture of one pixel; `encoded` is what is asked of it. */
function stubBrowser(size = 1, pixels = [1, 2, 3, 255]) {
	const written: number[][] = [];
	const encoded: unknown[] = [];
	const decode = vi.fn(async () => ({ width: size, height: size, close() {} }));
	vi.stubGlobal('createImageBitmap', decode);
	vi.stubGlobal(
		'OffscreenCanvas',
		class {
			getContext = () => ({
				drawImage() {},
				putImageData: ({ data }: ImageData) => void written.push([...data]),
				getImageData: () => ({ data: new Uint8ClampedArray(pixels) }),
			});
			async convertToBlob(options: { quality?: number }) {
				encoded.push(options);
				return new Blob([new Uint8Array(100 * (options.quality ?? 1))]);
			}
		},
	);
	return { decode, encoded, written };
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

it('does not denoise an opaque picture with a palette, which Visio hardly changes', async () => {
	const SIZE = 12;
	const grey = (i: number) => (i * 67) % 256;
	const pixels = Array.from({ length: SIZE * SIZE }, (_, i) => [grey(i), grey(i), grey(i), 255]);
	const png = (colourType: number) => {
		const bytes = new Uint8Array(60);
		bytes[25] = colourType;
		return { bytes, mimeType: 'image/png', pixelWidth: SIZE, pixelHeight: SIZE } as const;
	};
	const run = async (
		picture: Partial<PictureFilterRequest>,
		filter: Partial<PictureFilterRequest['filter']>,
		alpha = 255,
	) => {
		const from = pixels.flatMap(([r, g, b]) => [r!, g!, b!, alpha]);
		const { written } = stubBrowser(SIZE, from);
		const result = await filterPicture(
			request({ ...picture, filter: { blur: 0, sharpen: 0, denoise: 0, ...filter } }),
		);
		return result && written[0]!;
	};
	const denoise = { denoise: 0.5 };
	const gif = { ...png(3), mimeType: 'image/gif' } as const;
	expect(await run(png(3), denoise)).toBeNull();
	expect(await run(gif, denoise)).toBeNull();
	// The other cells still work, and pictures without a palette or that are see-through are denoised.
	const sharp = { sharpen: 0.5 };
	expect(await run(png(3), { ...denoise, ...sharp })).toEqual(await run(png(3), sharp));
	expect(await run(png(2), { ...denoise, ...sharp })).not.toEqual(await run(png(2), sharp));
	expect(await run(png(2), denoise)).not.toEqual(pixels.flat());
	expect(await run(gif, denoise, 128)).not.toBeNull();
});
