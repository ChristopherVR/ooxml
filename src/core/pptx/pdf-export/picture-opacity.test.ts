import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { encode } from 'jpeg-js';
import { encodeBase64 } from '../../digest';
import { decodePng } from '../../drawingml/raster-decode';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { PptxHandler } from '../index';
import type { PptxData } from '../core/types';
import { exportPptxPdf } from './index';

it.each([false, true])(
	'exports a local blob background with fixed opacity (tiled=%s)',
	async (tiled) => {
		const png = new Uint8Array(encodePng(2, 1, Uint8Array.of(255, 0, 0, 0, 0, 255)));
		const backgroundImage = URL.createObjectURL(new Blob([png], { type: 'image/png' }));
		try {
			const { bytes, report } = await exportPptxPdf({
				width: 200,
				height: 100,
				slides: [
					{
						id: '1',
						rId: 'rId1',
						slideNumber: 1,
						elements: [],
						backgroundImage,
						backgroundImageProperties: {
							imageEffects: { alphaModFix: 51 },
							...(tiled && { tileScaleX: 50, tileScaleY: 50 }),
						},
					},
				],
			});
			expect(report.omitted).toEqual([]);
			const page = await (await openPdf(bytes)).page(0, { images: true });
			expect(page.images.map(({ x, y }) => [x, y])).toEqual(
				tiled
					? [
							[0, 0],
							[75, 0],
							[0, 37.5],
							[75, 37.5],
						]
					: [[0, 0]],
			);
			expect(decodePng(page.images[0]?.data ?? new Uint8Array())?.rgb).toEqual(
				Uint8Array.of(255, 0, 0, 0, 0, 255),
			);
			expect(new TextDecoder().decode(bytes)).toContain('/ca 0.51');
		} finally {
			URL.revokeObjectURL(backgroundImage);
		}
	},
);

it('clips each headless PDF background tile to its source rectangle', async () => {
	const png = encodePng(4, 1, Uint8Array.of(255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0));
	const { bytes, report } = await exportPptxPdf({
		width: 200,
		height: 100,
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				backgroundImage: `data:image/png;base64,${encodeBase64(png)}`,
				backgroundImageProperties: { cropRight: 0.5, tileScaleX: 25, tileScaleY: 100 },
			},
		],
	});
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected page content');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(report.notes).toEqual([]);
	expect(content).toMatch(/0 0 m\s+100 0 l\s+100 100 l\s+0 100 l\s+h\s+W n/u);
	expect(content).toMatch(/200 0 0 -100 0 100 cm/u);
	expect(content).toMatch(/100 0 m\s+200 0 l\s+200 100 l\s+100 100 l\s+h\s+W n/u);
});

it('keeps fixed picture opacity and source alpha with or without other blip effects', async () => {
	const deck = new Uint8Array(
		await readFile(new URL('../__tests__/fixtures/e2e/image-alpha-effects.pptx', import.meta.url)),
	);
	const handler = new PptxHandler();
	const data = await handler.load(deck.buffer);
	// Use a decodable image with both opaque and translucent source pixels.
	const png = new Uint8Array(
		encodePng(2, 1, Uint8Array.of(255, 0, 0, 255, 0, 0), Uint8Array.of(255, 128)),
	);
	const { bytes, report } = await exportPptxPdf(data, {
		loadImage: async (path) => (path === 'ppt/media/image1.png' ? png.buffer : undefined),
	});
	const pdf = await openPdf(bytes);
	expect((await pdf.page(0, { images: true })).images).toHaveLength(2);
	expect(report.omitted).toEqual([]);
	expect(report.notes).toEqual([]);
	const raw = new TextDecoder().decode(bytes);
	expect(raw).toContain('/SMask');
	expect(raw).toContain('/ca 0.15');
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected page content');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(content.match(/\/GS0 gs/gu)).toHaveLength(2);
});

it('decodes JPEGs for bi-level conversion and applies brightness to the two output tones', async () => {
	const jpeg = encode(
		{
			width: 2,
			height: 1,
			data: Uint8Array.of(0, 0, 0, 255, 255, 255, 255, 255),
		},
		100,
	).data;
	const data: PptxData = {
		width: 200,
		height: 100,
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [
					{
						type: 'picture',
						id: 'jpeg',
						x: 0,
						y: 0,
						width: 200,
						height: 100,
						imageData: `data:image/jpeg;base64,${encodeBase64(jpeg)}`,
						imageEffects: { biLevel: 50, lum: { bright: 25 } },
					},
				],
			},
		],
	};
	const { bytes, report } = await exportPptxPdf(data);
	expect(report.omitted).toEqual([]);
	expect(report.notes).toEqual([]);
	const page = await (await openPdf(bytes)).page(0, { images: true });
	expect(decodePng(page.images[0]!.data!)?.rgb).toEqual(Uint8Array.of(63, 63, 63, 255, 255, 255));
});

it.each(['archive', 'inline'] as const)(
	'applies the native bi-level threshold to %s PNG samples and keeps their alpha',
	async (source) => {
		const png = new Uint8Array(
			encodePng(
				4,
				1,
				Uint8Array.of(127, 127, 127, 128, 128, 128, 255, 0, 255, 0, 255, 0),
				Uint8Array.of(255, 128, 255, 64),
			),
		);
		const image = {
			type: 'picture',
			id: 'threshold',
			x: 10,
			y: 10,
			width: 100,
			height: 25,
			...(source === 'archive'
				? { imagePath: 'ppt/media/ramp.png' }
				: { imageData: `data:image/png;base64,${encodeBase64(png)}` }),
			imageEffects: {
				biLevel: 50,
				alphaModFix: 75,
				alphaModFixRawXml: { '@_amt': '75000' },
				...(source === 'archive' && { grayscale: true, grayscaleRawXml: {} }),
			},
		} as const;
		const data: PptxData = {
			width: 960,
			height: 540,
			slides: [{ id: '1', rId: 'rId1', slideNumber: 1, elements: [image] }],
		};
		const { bytes, report } = await exportPptxPdf(
			data,
			source === 'archive' ? { loadImage: async () => png.buffer } : {},
		);
		expect(report.omitted).toEqual([]);
		expect(report.notes).toEqual([]);
		const page = await (await openPdf(bytes)).page(0, { images: true });
		const output = decodePng(page.images[0]!.data!);
		expect(output?.rgb).toEqual(Uint8Array.of(0, 0, 0, 255, 255, 255, 0, 0, 0, 255, 255, 255));
		expect(output?.alpha).toEqual(Uint8Array.of(255, 128, 255, 64));
		expect(new TextDecoder().decode(bytes)).toContain('/ca 0.75');
		expect(image.imageEffects.biLevel).toBe(50);
	},
);

it('bakes grayscale, luminance, duotone, and color-change picture effects and reports unsupported combinations', async () => {
	const png = new Uint8Array(encodePng(2, 1, Uint8Array.of(255, 0, 0, 0, 255, 0)));
	const dataUrl = `data:image/png;base64,${encodeBase64(png)}`;
	const slideOf = (imageEffects: Record<string, unknown>): PptxData => ({
		width: 200,
		height: 100,
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [
					{
						type: 'picture',
						id: 'p1',
						x: 0,
						y: 0,
						width: 200,
						height: 100,
						imageData: dataUrl,
						imageEffects,
					},
				],
			},
		],
	});

	// Standalone grayscale
	const gray = await exportPptxPdf(slideOf({ grayscale: true }));
	expect(gray.report.notes).toEqual([]);
	const grayImg = decodePng(
		(await (await openPdf(gray.bytes)).page(0, { images: true })).images[0]!.data!,
	);
	expect(grayImg?.rgb).toEqual(Uint8Array.of(54, 54, 54, 182, 182, 182));

	// Duotone + fixed opacity
	const duo = await exportPptxPdf(
		slideOf({ duotone: { color1: '#000000', color2: '#0000FF' }, alphaModFix: 50 }),
	);
	expect(duo.report.notes).toEqual([]);
	const duoImg = decodePng(
		(await (await openPdf(duo.bytes)).page(0, { images: true })).images[0]!.data!,
	);
	expect(duoImg?.rgb[0]).toBe(0);
	expect(duoImg?.rgb[2]).toBe(54);
	expect(duoImg?.rgb[5]).toBe(182);
	expect(new TextDecoder().decode(duo.bytes)).toContain('/ca 0.5');

	// Color change to transparent
	const clr = await exportPptxPdf(
		slideOf({ clrChange: { clrFrom: '#FF0000', clrToTransparent: true } }),
	);
	expect(clr.report.notes).toEqual([]);
	const clrImg = decodePng(
		(await (await openPdf(clr.bytes)).page(0, { images: true })).images[0]!.data!,
	);
	expect(clrImg?.alpha).toEqual(Uint8Array.of(0, 255));

	// Unsupported combination (grayscale + blur) still reports a note
	const unsupported = await exportPptxPdf(slideOf({ grayscale: true, blur: { radius: 4 } }));
	expect(unsupported.report.notes.length).toBeGreaterThan(0);
});
