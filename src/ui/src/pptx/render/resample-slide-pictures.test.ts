import { readFile } from 'node:fs/promises';

import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { PictureWorkerRequest } from '../web-components/picture-worker-protocol';
import { loadSlideThumbnail } from './load-slide-thumbnail';
import { resampleSlidePictures } from './resample-slide-pictures';

const worker = vi.hoisted(() => ({
	/** The pixel size the fake worker opens a source at; `blob:broken` fails to decode. */
	pixels: (url: string) =>
		url === 'blob:broken'
			? undefined
			: url === 'blob:small'
				? { width: 200, height: 150 }
				: { width: 4000, height: 3000 },
	requests: [] as PictureWorkerRequest[],
	active: 0,
	peak: 0,
	created: 0,
	closed: 0,
}));

vi.mock('../web-components/picture-worker-client', () => ({
	localPictureBlob: async (url: string) => new Blob([url]),
	createPictureWorker: () => ({
		created: ++worker.created,
		async open(blob: Blob) {
			worker.active++;
			worker.peak = Math.max(worker.peak, worker.active);
			// A decode takes a while, so previews drawn together overlap unless they take turns.
			await new Promise((resolve) => setTimeout(resolve, 1));
			const pixels = worker.pixels(await blob.text());
			worker.active--;
			if (!pixels) throw new Error('Cannot open picture');
			return pixels;
		},
		async send(request: PictureWorkerRequest) {
			worker.requests.push(request);
			return { kind: 'compressed', image: new Blob(['resampled']), deletedCrop: false };
		},
		close() {
			worker.closed++;
		},
	}),
}));

afterEach(() => {
	worker.requests.length = 0;
	worker.peak = 0;
	worker.created = 0;
	worker.closed = 0;
	vi.restoreAllMocks();
});

const box = { x: 0, y: 0, width: 384, height: 288 };
const picture = (id: string, imageData: string, extra: object = {}) =>
	({ id, type: 'picture', ...box, imageData, ...extra }) as PptxElement;

describe('resampleSlidePictures', () => {
	it('resamples each raster the slide draws and keeps the rest', async () => {
		const slide = {
			id: 's1',
			slideNumber: 1,
			backgroundImage: 'blob:photo',
			// Measured by its visible region, as React draws it.
			backgroundImageProperties: { cropLeft: 0.5 },
			elements: [
				picture('photo', 'blob:photo', { cropLeft: 0.25, cropRight: 0.25 }),
				{ id: 'g', type: 'group', ...box, children: [picture('nested', 'blob:photo')] },
				{
					id: 'fill',
					type: 'shape',
					...box,
					shapeStyle: { fillMode: 'image', fillImageUrl: 'blob:photo' },
				},
				picture('small', 'blob:small'),
				picture('broken', 'blob:broken'),
				picture('vector', 'blob:photo', { svgData: 'data:image/svg+xml,' }),
				picture('tile', 'blob:photo', { tileScaleX: 1 }),
			],
		} as PptxSlide;
		const owned: string[] = [];
		const result = await resampleSlidePictures(slide, { width: 1280, height: 720 }, 96, owned);

		type Drawn = { imageData?: string; shapeStyle?: { fillImageUrl?: string }; children?: Drawn[] };
		const [photo, group, fill, ...kept] = result.elements as Drawn[];
		expect(owned).toHaveLength(4);
		expect([
			photo?.imageData,
			group?.children?.[0]?.imageData,
			fill?.shapeStyle?.fillImageUrl,
			result.backgroundImage,
		]).toEqual(owned);
		// Already within the target, undecodable, drawn as SVG, tiled.
		expect(kept).toEqual(slide.elements.slice(3));
		// The frame, its crop and the slide size for the background reach the worker.
		const frame = { width: 384, height: 288, ppi: 96, deleteCrop: false };
		expect(worker.requests).toEqual([
			{ kind: 'compress', options: { ...frame, crop: [0.25, 0, 0.25, 0] } },
			{ kind: 'compress', options: { ...frame, crop: [0, 0, 0, 0] } },
			{ kind: 'compress', options: { ...frame, crop: [0, 0, 0, 0] } },
			{ kind: 'compress', options: { ...frame, width: 1280, height: 720, crop: [0.5, 0, 0, 0] } },
		]);
		expect(worker.peak).toBe(1);
		expect(worker.closed).toBe(1);
	});

	it('keeps a tiled background, which is drawn at its own pixel size', async () => {
		const slide = {
			id: 's1',
			slideNumber: 1,
			elements: [],
			backgroundImage: 'blob:photo',
			backgroundImageProperties: { tileScaleX: 100, tileScaleY: 100 },
		} as unknown as PptxSlide;
		const owned: string[] = [];
		const result = await resampleSlidePictures(slide, { width: 1280, height: 720 }, 96, owned);
		expect(result.backgroundImage).toBe('blob:photo');
		expect(owned).toEqual([]);
		expect(worker.created).toBe(0);
	});

	it('decodes one picture at a time across previews drawn together, in one worker', async () => {
		const slide = {
			id: 's1',
			slideNumber: 1,
			elements: [picture('a', 'blob:photo'), picture('b', 'blob:photo')],
		} as PptxSlide;
		const size = { width: 1280, height: 720 };
		const cards = await Promise.all(
			[0, 1, 2, 3].map(() => resampleSlidePictures(slide, size, 48, [])),
		);
		expect(cards).toHaveLength(4);
		expect(worker.requests).toHaveLength(8);
		expect(worker.peak).toBe(1);
		// Released once nothing waits; the next preview starts another.
		expect([worker.created, worker.closed]).toEqual([1, 1]);
		await resampleSlidePictures(slide, size, 48, []);
		expect([worker.created, worker.closed]).toEqual([2, 2]);
	});

	it('leaves a slide without pictures untouched and starts no worker', async () => {
		const slide = { id: 's1', slideNumber: 1, elements: [] } as unknown as PptxSlide;
		expect(await resampleSlidePictures(slide, { width: 1280, height: 720 }, 48, [])).toEqual(slide);
		expect(worker.created).toBe(0);
	});
});

describe('loadSlideThumbnail with ppi', () => {
	it('draws the resampled pictures and revokes their URLs on dispose', async () => {
		const bytes = await readFile(
			new URL(
				'../../../../core/pptx/__tests__/fixtures/embedded-assets-sample.pptx',
				import.meta.url,
			),
		);
		const revoke = vi.spyOn(URL, 'revokeObjectURL');
		const full = await loadSlideThumbnail(bytes);
		const thumbnail = await loadSlideThumbnail(bytes, { ppi: 48 });
		const urls = (slide: PptxSlide) =>
			slide.elements.flatMap((element) => ('imageData' in element ? [element.imageData] : []));
		const resampled = urls(thumbnail.slide).filter((url) => !urls(full.slide).includes(url));
		expect(resampled).toHaveLength(1);
		thumbnail.dispose();
		expect(revoke).toHaveBeenCalledWith(resampled[0]);
		full.dispose();
		await expect(loadSlideThumbnail(bytes, { ppi: 0 })).rejects.toThrow(RangeError);
	});
});
