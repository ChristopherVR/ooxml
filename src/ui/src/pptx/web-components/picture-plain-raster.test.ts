import { afterEach, describe, expect, it, vi } from 'vitest';

import { canProcessPictureRaster, isVectorPicture } from './picture-ribbon-state';
import {
	AnimatedPictureError,
	stillPicture,
	svgPictureSize,
	usablePicture,
} from './picture-plain-raster';

const rasterizeSvg = vi.hoisted(() => vi.fn());
vi.mock('../../picture-svg', () => ({ rasterizeSvg }));
const convertMetafileToDataUrl = vi.hoisted(() => vi.fn());
vi.mock('ooxml-core/pptx', async (original) => ({
	...(await original<typeof import('ooxml-core/pptx')>()),
	convertMetafileToDataUrl,
}));
vi.mock('./picture-worker-client', () => ({
	localPictureBlob: async () => new Blob(['png'], { type: 'image/png' }),
	pictureDataUrl: async (blob: Blob) => `data:${blob.type}`,
}));

function gif(width: number, height: number): Blob {
	const bytes = new Uint8Array(40);
	bytes.set([71, 73, 70, 56, 57, 97, width, 0, height, 0]);
	return new Blob([bytes]);
}

function decoder(width: number, height: number) {
	const close = vi.fn();
	vi.stubGlobal(
		'createImageBitmap',
		vi.fn(async () => ({ width, height, close })),
	);
	vi.stubGlobal(
		'OffscreenCanvas',
		class {
			getContext = () => ({ drawImage: vi.fn() });
			convertToBlob = async () => new Blob(['png'], { type: 'image/png' });
		},
	);
	return close;
}

afterEach(() => vi.unstubAllGlobals());

describe('usablePicture', () => {
	const { signal } = new AbortController();

	it('keeps a GIF, and turns it into a PNG when its pixels are edited', async () => {
		const close = decoder(20, 10);
		expect(await usablePicture(gif(20, 10), false, signal)).toEqual({ data: 'data:image/gif' });
		const edited = await usablePicture(gif(20, 10), true, signal);
		expect('png' in edited && edited.png.type).toBe('image/png');
		expect(close).toHaveBeenCalledTimes(2);
	});

	it('refuses a picture whose size is not what its header says', async () => {
		const close = decoder(2000, 10);
		await expect(usablePicture(gif(20, 10), false, signal)).rejects.toThrow(/size/u);
		expect(close).toHaveBeenCalledOnce();
	});

	it('takes a WebP that its metadata turns on its side', async () => {
		const bytes = new Uint8Array(40);
		bytes.set([82, 73, 70, 70, 0, 0, 0, 0, 87, 69, 66, 80, 86, 80, 56, 88]);
		bytes.set([19, 0, 0, 9, 0, 0], 24);
		decoder(10, 20);
		expect(await usablePicture(new Blob([bytes]), false, signal)).toHaveProperty('png');
	});

	it('takes an SVG together with a PNG of it, also one that its type does not name', async () => {
		rasterizeSvg.mockResolvedValue({ png: new Uint8Array([1, 2]), width: 30, height: 20 });
		const text = '<?xml version="1.0"?>\n<svg xmlns="http://www.w3.org/2000/svg"/>';
		for (const type of ['image/svg+xml', '']) {
			const usable = await usablePicture(new Blob([text], { type }), false, signal);
			expect(usable).toMatchObject({ svg: 'data:image/svg+xml' });
			expect('png' in usable && [usable.png.type, usable.png.size]).toEqual(['image/png', 2]);
		}
		expect(await svgPictureSize(new Blob([text]))).toEqual({ width: 30, height: 20 });
		rasterizeSvg.mockRejectedValue(new Error('damaged'));
		await expect(usablePicture(new Blob(['<html/>']), false, signal)).rejects.toThrow(/damaged/u);
	});

	it('turns a still GIF of the slide into a PNG, and refuses to stop a moving one', async () => {
		decoder(4, 4);
		const frame = [0x2c, 0, 0, 0, 0, 4, 0, 4, 0, 0, 2, 1, 0, 0];
		const picture = (...frames: number[][]) =>
			new Blob([
				new Uint8Array([71, 73, 70, 56, 57, 97, 4, 0, 4, 0, 0, 0, 0, ...frames.flat(), 0x3b, 0, 0]),
			]);
		expect((await stillPicture(picture(frame), signal)).type).toBe('image/png');
		await expect(stillPicture(picture(frame, frame), signal)).rejects.toThrow(AnimatedPictureError);
	});

	it('takes an EMF with a drawing of it, and keeps the file', async () => {
		const emf = new Uint8Array(108);
		const view = new DataView(emf.buffer);
		view.setUint32(0, 1, true);
		view.setUint32(40, 0x464d4520, true);
		convertMetafileToDataUrl.mockResolvedValue('data:image/png;base64,AAAA');
		const usable = await usablePicture(new Blob([emf]), false, signal);
		expect(usable).toMatchObject({ vector: true, source: 'data:image/x-emf' });
		convertMetafileToDataUrl.mockResolvedValue(null);
		await expect(usablePicture(new Blob([emf]), false, signal)).rejects.toThrow(/process/u);
	});

	it('leaves other files to the picture worker', async () => {
		const file = new Blob([new Uint8Array(40)]);
		expect(await usablePicture(file, false, signal)).toEqual({ png: file });
	});
});

describe('canProcessPictureRaster', () => {
	it('processes a GIF, also one chosen in this session', () => {
		const base = { id: 'p', type: 'picture' as const, x: 0, y: 0, width: 1, height: 1 };
		const loaded = { ...base, imagePath: 'ppt/media/image1.gif' };
		const chosen = { ...base, imageDataEdited: true, imageData: 'data:image/gif;base64,AAAA' };
		for (const picture of [loaded, chosen]) {
			expect(canProcessPictureRaster(picture)).toBe(true);
		}
	});

	it('only measures an EMF or WMF, and processes a TIFF', () => {
		const base = { id: 'p', type: 'picture' as const, x: 0, y: 0, width: 1, height: 1 };
		const chosen = { ...base, imageDataEdited: true, imageData: 'data:image/png;base64,AAAA' };
		for (const picture of [
			{ ...base, imagePath: 'ppt/media/image1.emf' },
			{ ...chosen, imageSourceData: 'data:image/x-wmf;base64,AAAA' },
		]) {
			expect(isVectorPicture(picture)).toBe(true);
			expect(canProcessPictureRaster(picture)).toBe(false);
			expect(canProcessPictureRaster(picture, true)).toBe(true);
		}
		for (const picture of [
			{ ...base, imagePath: 'ppt/media/image1.tiff' },
			{ ...chosen, imageSourceData: 'data:image/tiff;base64,AAAA' },
		]) {
			expect(canProcessPictureRaster(picture)).toBe(true);
		}
	});

	it('only measures an SVG, and only one of the file or chosen here', () => {
		const base = { id: 'p', type: 'picture' as const, x: 0, y: 0, width: 1, height: 1 };
		const png = { ...base, imagePath: 'ppt/media/image1.png' };
		for (const picture of [
			{ ...png, svgPath: 'ppt/media/image1.svg' },
			{ ...png, svgData: 'data:image/svg+xml;base64,AAAA' },
		]) {
			expect(canProcessPictureRaster(picture)).toBe(false);
			expect(canProcessPictureRaster(picture, true)).toBe(true);
		}
		expect(canProcessPictureRaster({ ...png, svgPath: 'https://example.com/a.svg' }, true)).toBe(
			false,
		);
	});
});
