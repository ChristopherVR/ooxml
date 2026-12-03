import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import { encodePng } from '../../drawingml/raster-encode';
import { loadDocx } from '../../docx/parse';
import { exportDocxPdf } from '../../docx/pdf-export';
import { exportPptxPdf } from '../../pptx/pdf-export';
import type { PptxData } from '../../pptx/core/types';
import { openPdf } from '../index';

function photoPng(width: number, height: number): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	let seed = 0x55aa55aa;
	for (let i = 0; i < rgb.length; i++) {
		seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
		rgb[i] = (seed >>> 24) & 0xff;
	}
	return encodePng(width, height, rgb);
}

describe('PDF export optimizeFor: minimumSize (#503)', () => {
	it('downsamples and recompresses DOCX pictures while keeping text vector and supporting pdfA', async () => {
		const enc = (s: string) => new TextEncoder().encode(s);
		const bigPng = photoPng(600, 400);
		const docx = zipSync({
			'[Content_Types].xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
			),
			'_rels/.rels': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
			),
			'word/_rels/document.xml.rels': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/photo.png"/></Relationships>`,
			),
			'word/document.xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Hello Minimum Size</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="609600"/><wp:docPr id="1" name="Photo" descr="Photo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Photo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="914400" cy="609600"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`,
			),
			'word/media/photo.png': bigPng,
		});
		const loaded = await loadDocx(docx);
		const media = new Map([['word/media/photo.png', bigPng]]);
		const standard = await exportDocxPdf(loaded.model, { media, pdfA: true });
		const minimal = await exportDocxPdf(loaded.model, {
			media,
			optimizeFor: 'minimumSize',
			targetPpi: 96,
			jpegQuality: 0.75,
			pdfA: true,
		});

		expect(minimal.bytes.byteLength).toBeLessThan(standard.bytes.byteLength);
		expect(minimal.report.downsampledPictures).toBe(1);
		expect(minimal.report.pdfA).toBeDefined();
		const standardPage = await (await openPdf(standard.bytes)).page(0, { images: true });
		const minimalPage = await (await openPdf(minimal.bytes)).page(0, { images: true });
		expect(standardPage.images[0]).toMatchObject({ pixelWidth: 199, pixelHeight: 133 });
		expect(minimalPage.images[0]).toMatchObject({
			pixelWidth: 96,
			pixelHeight: 64,
			format: 'jpeg',
		});
		expect(minimalPage.spans.map(({ text }) => text).join('')).toContain('Hello Minimum Size');
	});

	it('downsamples PPTX pictures when optimizeFor is minimumSize', async () => {
		const bigPng = photoPng(600, 400);
		const dataUrl = `data:image/png;base64,${Buffer.from(bigPng).toString('base64')}`;
		const presentation: PptxData = {
			width: 960,
			height: 540,
			slides: [
				{
					id: 'slide1',
					slideNumber: 1,
					elements: [
						{
							id: 'img1',
							type: 'image',
							x: 20,
							y: 20,
							width: 96,
							height: 64,
							imageData: dataUrl,
						},
					],
				},
			],
		} as unknown as PptxData;

		const standard = await exportPptxPdf(presentation);
		const minimal = await exportPptxPdf(presentation, {
			optimizeFor: 'minimumSize',
			targetPpi: 96,
			jpegQuality: 0.75,
		});

		expect(minimal.bytes.byteLength).toBeLessThan(standard.bytes.byteLength / 3);
		expect(minimal.report.downsampledPictures).toBe(1);
	});
});
