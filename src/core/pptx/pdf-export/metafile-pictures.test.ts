import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { bitmapEmf } from '../../drawingml/test-support/bitmap-emf';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import type { PptxData } from '../core/types';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

async function pageContent(bytes: Uint8Array): Promise<string> {
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the exported page content stream');
	return new TextDecoder().decode(await document.streamBytes(stream));
}

/** A placeable WMF of `records` ([function, ...16-bit parameters]) in a 200 x 100 window. */
function wmf(records: number[][]): Uint8Array {
	const words: number[] = [];
	let largest = 0;
	for (const [fn, ...params] of [[0x020b, 0, 0], [0x020c, 100, 200], ...records, [0]]) {
		words.push(3 + params.length, 0, fn!, ...params);
		largest = Math.max(largest, 3 + params.length);
	}
	const place = [0xcdd7, 0x9ac6, 0, 0, 0, 200, 100, 1440, 0, 0];
	const header = [1, 9, 0x0300, 9 + words.length, 0, 1, largest, 0, 0];
	const checksum = place.reduce((sum, word) => sum ^ word, 0);
	return new Uint8Array(Uint16Array.from([...place, checksum, ...header, ...words]).buffer);
}

function pictureDeck(imagePath: string): PptxData {
	return {
		width: 960,
		height: 540,
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [{ type: 'picture', id: 'p', imagePath, x: 96, y: 96, width: 384, height: 192 }],
			},
		],
	};
}

it('draws WMF and EMF pictures as vectors with their text, as PowerPoint does', async () => {
	// A WMF (blue rectangle, orange ellipse, white "Sample") and an EMF (green rectangle,
	// white ellipse) side by side. PowerPoint 16 writes both as vector paths and "Sample" as text.
	const source = await readFile(
		new URL('./__fixtures__/metafile-pictures/metafile-pictures.pptx', import.meta.url),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(source).buffer);
		const { bytes, report } = await exportPptxPdf(data, {
			loadImage: (path) => handler.getMediaArrayBuffer(path),
		});
		expect(report.omitted).toEqual([]);
		const page = await (await openPdf(bytes)).page(0, { images: true });
		expect(page.images).toEqual([]);
		const texts = page.spans.map(({ text }) => text);
		expect(texts).toContain('Sample');
		expect(texts).not.toContain('image');
		const sample = page.spans.find(({ text }) => text === 'Sample')!;
		// PowerPoint: x 72.06 pt, 31.6 pt text.
		expect(sample.x).toBeCloseTo(72, 0);
		const content = await pageContent(bytes);
		expect(content).toContain('0.266667 0.447059 0.768627 rg');
		expect(content).toContain('0.929412 0.490196 0.192157 rg');
		expect(content).toContain('0.439216 0.678431 0.278431 rg');
	} finally {
		handler.dispose();
	}
});

it('draws a metafile that reads back its own pixels as a picture', async () => {
	// A filled rectangle, then a flood fill: the vector replay cannot follow the fill.
	const bytes = wmf([
		[0x02fc, 0, 0x00ff, 0, 0],
		[0x012d, 0],
		[0x041b, 90, 190, 10, 10],
		[0x0419, 0, 0, 50, 100],
	]);
	const { bytes: pdf, report } = await exportPptxPdf(pictureDeck('ppt/media/image1.wmf'), {
		loadImage: async () => bytes.slice().buffer,
	});
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(pdf)).page(0, { images: true });
	expect(page.images).toHaveLength(1);
	expect(page.images[0]).toMatchObject({ x: 72, y: 72, width: 288, height: 144 });
});

it('keeps the placeholder for metafile bytes the converter cannot read', async () => {
	const bytes = new Uint8Array(96);
	new DataView(bytes.buffer).setUint32(0, 1, true);
	const { report } = await exportPptxPdf(pictureDeck('ppt/media/image1.emf'), {
		loadImage: async () => bytes.buffer,
	});
	expect(report.omitted).toEqual([
		{ kind: 'picture', reason: 'Only a placeholder was available.', slides: [1] },
	]);
});

it('keeps the caption searchable beside the bitmap in a 2.8 MB EMF', async () => {
	const emf = bitmapEmf(1000, 700, 'Quarterly report');
	const { bytes, report } = await exportPptxPdf(pictureDeck('ppt/media/image1.emf'), {
		loadImage: async () => emf.buffer,
	});
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0, { images: true });
	expect(page.images).toHaveLength(1);
	expect(page.spans.map(({ text }) => text).join('')).toContain('Quarterly report');
	expect(page.images[0]).toMatchObject({ x: 72, y: 72, pixelWidth: 1000, pixelHeight: 700 });
	expect(page.images[0]?.width).toBeCloseTo(288, 0);
	expect(page.images[0]?.height).toBeCloseTo(144, 0);
});
