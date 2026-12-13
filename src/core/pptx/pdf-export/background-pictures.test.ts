import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { encodeBase64 } from '../../digest';
import { decodePng } from '../../drawingml/raster-decode';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import type { PptxData } from '../core/types';
import { exportPptxPdf } from './index';

it('renders the inherited picture background of a loaded deck with or without a media loader (#643)', async () => {
	const bytes = new Uint8Array(
		await readFile(
			new URL('../../../../samples/pptx/product-launch-keynote.pptx', import.meta.url),
		),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(bytes.buffer);
		expect(data.slides[0]?.backgroundImage).toMatch(/^blob:/);
		for (const loadImage of [undefined, (path: string) => handler.getMediaArrayBuffer(path)]) {
			const result = await exportPptxPdf(data, { slides: [0], ...(loadImage && { loadImage }) });
			expect(result.report.omitted).toEqual([]);
			const page = await (await openPdf(result.bytes)).page(0, { images: true });
			expect(page.images[0]).toMatchObject({ x: 0, y: 0 });
			expect(page.images[0]?.width).toBeCloseTo(data.width * 0.75, 1);
			expect(page.images[0]?.height).toBeCloseTo(data.height * 0.75, 1);
		}
	} finally {
		handler.dispose();
	}
});

it('paints a local picture background without a media loader (#643)', async () => {
	const bitmap = new Uint8Array(encodePng(1, 1, Uint8Array.of(255, 0, 0)));
	const backgroundImage = URL.createObjectURL(new Blob([bitmap], { type: 'image/png' }));
	try {
		const data: PptxData = {
			width: 200,
			height: 100,
			slides: [{ id: '1', rId: 'rId1', slideNumber: 1, backgroundImage, elements: [] }],
		};
		const { bytes, report } = await exportPptxPdf(data);
		expect(report.omitted).toEqual([]);
		const page = await (await openPdf(bytes)).page(0, { images: true });
		expect(page.images).toHaveLength(1);
		expect(data.slides[0]?.backgroundImage).toBe(backgroundImage);
	} finally {
		URL.revokeObjectURL(backgroundImage);
	}
});

it.each([
	['layout-background-image', false],
	['layout-background-image', true],
	['slide-background-image', false],
	['slide-background-image', true],
	['picture-control', true],
] as const)(
	'fills the page in the original %s deck with media loader=%s (#643)',
	async (name, loadMedia) => {
		const source = new Uint8Array(
			await readFile(new URL(`./__fixtures__/issue-643/${name}.pptx`, import.meta.url)),
		);
		const handler = new PptxHandler();
		try {
			const data = await handler.load(source.buffer);
			const { bytes, report } = await exportPptxPdf(data, {
				...(loadMedia && { loadImage: (path) => handler.getMediaArrayBuffer(path) }),
			});
			expect(report.omitted).toEqual([]);
			const pdf = await openPdf(bytes);
			expect(pdf.pageCount).toBe(1);
			const page = await pdf.page(0, { images: true });
			expect(page.images).toHaveLength(1);
			expect(page.images[0]).toMatchObject({ x: 0, y: 0, width: 960, height: 540 });
		} finally {
			handler.dispose();
		}
	},
);

it.each(['image-master-solid-layout', 'image-master-solid-slide', 'gradient-master-solid-slide'])(
	'lets the nearest background in %s hide the picture or gradient above it, as PowerPoint does',
	async (name) => {
		const source = new Uint8Array(
			await readFile(
				new URL(`./__fixtures__/background-inheritance/${name}.pptx`, import.meta.url),
			),
		);
		const handler = new PptxHandler();
		try {
			const data = await handler.load(source.buffer);
			const slide = data.slides[0];
			expect(slide?.backgroundColor?.toLowerCase()).toBe('#fff2cc');
			expect(slide?.backgroundImage).toBeUndefined();
			expect(slide?.backgroundGradient).toBeFalsy();
			const { bytes } = await exportPptxPdf(data, {
				loadImage: (path) => handler.getMediaArrayBuffer(path),
			});
			const page = await (await openPdf(bytes)).page(0, { images: true });
			expect(page.images).toEqual([]);
		} finally {
			handler.dispose();
		}
	},
);

it('keeps color and grayscale distinct when two programmatic slides share a background picture', async () => {
	const png = encodePng(1, 1, Uint8Array.of(200, 60, 30));
	const backgroundImage = `data:image/png;base64,${encodeBase64(png)}`;
	const slide = { id: '1', rId: 'rId1', slideNumber: 1, backgroundImage, elements: [] };
	const data: PptxData = {
		width: 200,
		height: 100,
		slides: [
			slide,
			{
				...slide,
				id: '2',
				rId: 'rId2',
				slideNumber: 2,
				backgroundImageProperties: { imageEffects: { grayscale: true, alphaModFix: 60 } },
			},
		],
	};
	const { bytes, report } = await exportPptxPdf(data);
	expect(report.omitted).toEqual([]);
	expect(report.notes).toEqual([]);
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(2);
	const color = (await pdf.page(0, { images: true })).images[0];
	const gray = (await pdf.page(1, { images: true })).images[0];
	assert(color?.data, 'expected a color background image in the first PDF page');
	assert(gray?.data, 'expected a grayscale background image in the second PDF page');
	expect(decodePng(color.data)?.rgb).toEqual(Uint8Array.of(200, 60, 30));
	expect(decodePng(gray.data)?.rgb).toEqual(Uint8Array.of(88, 88, 88));
	expect(new TextDecoder().decode(bytes)).toContain('/ca 0.6');
});
