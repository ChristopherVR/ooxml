import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { PDF_SVG_NOTES } from '../../pdf/write';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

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
	expect(report.notes).toEqual([PDF_SVG_NOTES.filterDropped]);
	const raw = new TextDecoder().decode(bytes);
	expect(raw).toContain('/SMask');
	expect(raw).toContain('/ca 0.15');
	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected page content');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(content.match(/\/GS0 gs/gu)).toHaveLength(2);
});
