// @vitest-environment happy-dom
import { deflateSync } from 'node:zlib';

import { buildVectorPdf } from 'ooxml-core/pdf/write';
import type { PdfImageResource } from 'ooxml-core/pdf/write';
import { describe, expect, it } from 'vitest';

import { resolvePdfExportSelection } from '../render/pdf-export-range';
import { IDENTITY } from './pdf-vector-display-list';
import type { DisplayItem } from './pdf-vector-display-list';
import { optimizeSlideImages } from './pdf-vector-optimize';
import { paintSlide } from './pdf-vector-paint.test-support';

const SIZE = 1200;
/** A large photo-like picture: smooth gradients with noise, so it does not compress to nothing. */
function photo(): PdfImageResource {
	const data = new Uint8Array(SIZE * SIZE * 3);
	let seed = 7;
	for (let i = 0; i < data.length; i++) {
		seed = (seed * 1103515245 + 12345) & 0x7fffffff;
		data[i] = ((i / 3) % SIZE) / 5 + (seed % 40);
	}
	return { width: SIZE, height: SIZE, data };
}

const pictureItem = (image: PdfImageResource): DisplayItem => ({
	kind: 'image',
	matrix: IDENTITY,
	clips: [],
	alpha: 1,
	x: 0,
	y: 0,
	width: 480,
	height: 480,
	image,
});

const size = { canvasWidth: 1280, canvasHeight: 720, pageWidth: 960, pageHeight: 540 };
const pdfBytes = (items: DisplayItem[]) => buildVectorPdf([paintSlide(items, size).page]).length;

describe('Save as PDF > Optimize for', () => {
	it('Minimum size writes a smaller file for a deck with a large picture', async () => {
		const standard = [pictureItem(photo())];
		const minimum = [pictureItem(photo())];
		const downsampled = await optimizeSlideImages(minimum, new Map());
		expect(downsampled).toBe(1);
		const shrunk = (minimum[0] as { image: PdfImageResource }).image;
		// 480 css px at 150 ppi is 750 px.
		expect(shrunk.width).toBe(750);
		expect(pdfBytes(minimum)).toBeLessThan(pdfBytes(standard) / 2);
	});

	it('also recompresses an opaque PNG that is embedded as is (PNG predictor)', async () => {
		const raw = photo();
		const rows = Buffer.alloc((SIZE * 3 + 1) * SIZE);
		for (let y = 0; y < SIZE; y++)
			Buffer.from(raw.data.subarray(y * SIZE * 3, (y + 1) * SIZE * 3)).copy(
				rows,
				y * (SIZE * 3 + 1) + 1,
			);
		const png: PdfImageResource = {
			width: SIZE,
			height: SIZE,
			data: new Uint8Array(deflateSync(rows)),
			filter: 'FlateDecode',
			pngPredictor: 3,
			bitsPerComponent: 8,
		};
		const items = [pictureItem(png)];
		expect(await optimizeSlideImages(items, new Map())).toBe(1);
		const shrunk = (items[0] as { image: PdfImageResource }).image;
		expect(shrunk.width).toBe(750);
		expect(shrunk.data.length).toBeLessThan(png.data.length / 2);
	});

	it('recompresses a browser-decoded picture (Flate RGB), which is what the editor yields', async () => {
		const flate: PdfImageResource = {
			width: SIZE,
			height: SIZE,
			data: new Uint8Array(deflateSync(photo().data)),
			filter: 'FlateDecode',
		};
		const items = [pictureItem(flate)];
		expect(await optimizeSlideImages(items, new Map())).toBe(1);
		const shrunk = (items[0] as { image: PdfImageResource }).image;
		expect(shrunk.width).toBe(750);
		expect(shrunk.data.length).toBeLessThan(flate.data.length / 2);
	});

	it('optimizes a picture used twice once and never upscales a small one', async () => {
		const shared = photo();
		const small: PdfImageResource = { width: 40, height: 40, data: new Uint8Array(40 * 40 * 3) };
		const items = [pictureItem(shared), pictureItem(shared), pictureItem(small)];
		const cache = new Map();
		await optimizeSlideImages(items, cache);
		const [a, b, c] = items.map((item) => (item as { image: PdfImageResource }).image);
		expect(b).toBe(a);
		expect(c!.width).toBeLessThanOrEqual(40);
	});

	it('keeps enough pixels for a picture drawn larger by its group', async () => {
		const item = { ...pictureItem(photo()), matrix: [2, 0, 0, 2, 0, 0] } as DisplayItem;
		await optimizeSlideImages([item], new Map());
		// 960 css px at 150 ppi needs 1500 px: the 1200 px picture must not be reduced.
		expect((item as { image: PdfImageResource }).image.width).toBe(SIZE);
	});

	it('encodes again when a later use is drawn taller, though not wider', async () => {
		const shared = photo();
		const wide = { ...pictureItem(shared), width: 480, height: 100 } as DisplayItem;
		const tall = { ...pictureItem(shared), width: 100, height: 480 } as DisplayItem;
		const cache = new Map();
		await optimizeSlideImages([wide, tall], cache);
		expect(cache.get(shared)).toMatchObject({ width: 480, height: 480 });
		expect((tall as { image: PdfImageResource }).image.height).toBe(750);
	});

	it('keeps a flat drawing whose JPEG would be larger than the original', async () => {
		const data = new Uint8Array(SIZE * SIZE * 3).fill(200);
		for (let i = 0; i < data.length; i += 3 * 40) data[i] = 20;
		const flat: PdfImageResource = {
			width: SIZE,
			height: SIZE,
			data: new Uint8Array(deflateSync(data)),
			filter: 'FlateDecode',
		};
		const item = pictureItem(flat);
		expect(await optimizeSlideImages([item], new Map())).toBe(0);
		expect((item as { image: PdfImageResource }).image).toBe(flat);
	});

	it('the dialog choice reaches the export selection, for every range', () => {
		const choice = {
			range: 'all' as const,
			from: 1,
			to: 3,
			includeHiddenSlides: false,
			optimizeFor: 'minimumSize' as const,
		};
		for (const range of ['all', 'current', 'selection', 'slides'] as const) {
			expect(resolvePdfExportSelection({ ...choice, range }, 0).optimizeFor).toBe('minimumSize');
		}
		expect(resolvePdfExportSelection({ ...choice, optimizeFor: undefined }, 0)).not.toHaveProperty(
			'optimizeFor',
		);
	});
});
