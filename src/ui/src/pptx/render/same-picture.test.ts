// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { isSamePicture } from './same-picture';

/** A file that starts like a PNG of this size. */
function png(width: number, height: number, tag = 0): Blob {
	const bytes = new Uint8Array(25);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 0x89504e47);
	view.setUint32(16, width);
	view.setUint32(20, height);
	bytes[24] = tag;
	return new Blob([bytes], { type: 'image/png' });
}
/** What a decoder shows for the two blobs, in the order they are asked for. */
function decode(...pictures: number[][]) {
	const queue = [...pictures];
	vi.stubGlobal(
		'createImageBitmap',
		vi.fn(async () => ({ width: 1, height: 1, close: vi.fn() })),
	);
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
		() =>
			({
				drawImage: vi.fn(),
				getImageData: () => ({ data: Uint8ClampedArray.from(queue.shift()!) }),
			}) as never,
	);
}

afterEach(() => {
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

describe('isSamePicture', () => {
	it('does not decode a picture of another size or kind', async () => {
		decode();
		expect(await isSamePicture(png(2, 1), png(60_000, 60_000))).toBe(false);
		expect(await isSamePicture(png(2, 1), new Blob(['GIF89a']))).toBe(false);
		expect(await isSamePicture(null, png(2, 1))).toBe(false);
		expect(createImageBitmap).not.toHaveBeenCalled();
	});

	it('compares what is shown, not the bytes', async () => {
		decode([10, 20, 30, 255, 9, 9, 9, 0], [12, 18, 30, 255, 200, 0, 0, 0]);
		expect(await isSamePicture(png(2, 1), png(2, 1, 7))).toBe(true);
		decode([10, 20, 30, 255], [90, 20, 30, 255]);
		expect(await isSamePicture(png(1, 1), png(1, 1))).toBe(false);
		decode([10, 20, 30, 255], [10, 20, 30, 0]);
		expect(await isSamePicture(png(1, 1), png(1, 1))).toBe(false);
	});

	it('goes by the size where a browser cannot compare', async () => {
		vi.stubGlobal('createImageBitmap', undefined);
		expect(await isSamePicture(png(1, 1), png(1, 1))).toBe(true);
	});
});
