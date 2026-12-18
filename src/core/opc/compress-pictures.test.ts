import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import { encodePng } from '../drawingml/raster-encode';
import {
	compressPackagePictures,
	compressPictureBytes,
	pictureTargetPixels,
} from './compress-pictures';
import { indexZipArchive, inflateZipEntry } from './zip-archive';

function makeLargeOpaquePng(width: number, height: number): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	let seed = 0x12345678;
	for (let i = 0; i < rgb.length; i++) {
		seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
		rgb[i] = (seed >>> 24) & 0xff;
	}
	return encodePng(width, height, rgb);
}

function makeTransparentPng(width: number, height: number): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	const alpha = new Uint8Array(width * height);
	let seed = 0x87654321;
	for (let i = 0; i < width * height; i++) {
		seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
		rgb[i * 3] = (seed >>> 24) & 0xff;
		rgb[i * 3 + 1] = (seed >>> 16) & 0xff;
		rgb[i * 3 + 2] = (seed >>> 8) & 0xff;
		alpha[i] = i % 2 === 0 ? 128 : 255;
	}
	return encodePng(width, height, rgb, alpha);
}

function makeAnimatedGif(): Uint8Array {
	// Minimal 2-frame GIF89a (1x1)
	return new Uint8Array([
		0x47,
		0x49,
		0x46,
		0x38,
		0x39,
		0x61, // GIF89a
		1,
		0,
		1,
		0,
		0x80,
		0,
		0, // LSD (2-color GCT)
		0,
		0,
		0,
		255,
		255,
		255, // GCT
		0x2c,
		0,
		0,
		0,
		0,
		1,
		0,
		1,
		0,
		0,
		2,
		2,
		0x4c,
		0x01,
		0, // frame 1
		0x2c,
		0,
		0,
		0,
		0,
		1,
		0,
		1,
		0,
		0,
		2,
		2,
		0x4c,
		0x01,
		0, // frame 2
		0x3b, // trailer
	]);
}

describe('compressPackagePictures (#501)', () => {
	it('downsamples opaque PNG to JPEG in a DOCX, preserves transparent PNG, skips SVG and animated GIF', async () => {
		const enc = (s: string) => new TextEncoder().encode(s);
		const opaquePng = makeLargeOpaquePng(600, 400);
		const transparentPng = makeTransparentPng(400, 400);
		const svg = enc('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>');
		const animGif = makeAnimatedGif();

		// 1 inch = 914400 EMU; drawn at 1" x 0.67" -> at 96 ppi, target is 96x64
		const docx = zipSync({
			'[Content_Types].xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/><Default Extension="gif" ContentType="image/gif"/></Types>`,
			),
			'word/_rels/document.xml.rels': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/photo.png"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/icon.svg"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/anim.gif"/></Relationships>`,
			),
			'word/document.xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="609600"/><a:blip r:embed="rId1"/><a:srcRect l="10000" t="10000" r="10000" b="10000"/></wp:inline></w:drawing></w:r><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:blip r:embed="rId2"/></wp:inline></w:drawing></w:r><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:blip r:embed="rId3"/></wp:inline></w:drawing></w:r><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:blip r:embed="rId4"/></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`,
			),
			'word/media/photo.png': opaquePng,
			'word/media/logo.png': transparentPng,
			'word/media/icon.svg': svg,
			'word/media/anim.gif': animGif,
		});

		const result = await compressPackagePictures(docx, {
			targetPpi: 96,
			deleteCroppedAreas: true,
			jpegQuality: 0.8,
		});

		expect(result.report.bytesAfter).toBeLessThan(result.report.bytesBefore);
		const photo = result.report.rewritten.find((r) => r.partName === 'word/media/photo.png');
		expect(photo).toBeDefined();
		expect(photo?.newPartName).toBe('word/media/photo.jpg');
		expect(photo?.deletedCrop).toBe(true);
		expect(photo!.widthAfter).toBeLessThanOrEqual(96);
		expect(photo!.bytesAfter).toBeLessThan(photo!.bytesBefore);

		const logo = result.report.rewritten.find((r) => r.partName === 'word/media/logo.png');
		expect(logo).toBeDefined();
		expect(logo?.newPartName).toBe('word/media/logo.png');
		expect(logo!.widthAfter).toBeLessThanOrEqual(96);

		expect(result.report.skipped).toEqual(
			expect.arrayContaining([
				{ partName: 'word/media/icon.svg', reason: 'vector' },
				{ partName: 'word/media/anim.gif', reason: 'animated-gif' },
			]),
		);

		const outArchive = indexZipArchive(result.bytes)!;
		expect(outArchive).not.toBeNull();
		expect(outArchive.entries.has('word/media/photo.jpg')).toBe(true);
		expect(outArchive.entries.has('word/media/photo.png')).toBe(false);
		const relsText = new TextDecoder().decode(
			inflateZipEntry(outArchive.entries.get('word/_rels/document.xml.rels')!),
		);
		expect(relsText).toContain('Target="media/photo.jpg"');
		const docText = new TextDecoder().decode(
			inflateZipEntry(outArchive.entries.get('word/document.xml')!),
		);
		expect(docText).not.toContain('a:srcRect');
		const ctText = new TextDecoder().decode(
			inflateZipEntry(outArchive.entries.get('[Content_Types].xml')!),
		);
		expect(ctText).toContain('Extension="jpg"');
	});

	it('works on PPTX packages and never upscales small images', async () => {
		const enc = (s: string) => new TextEncoder().encode(s);
		const bigPng = makeLargeOpaquePng(500, 500);
		const pptx = zipSync({
			'[Content_Types].xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>`,
			),
			'ppt/slides/_rels/slide1.xml.rels': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>`,
			),
			'ppt/slides/slide1.xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:pic><p:blipFill><a:blip r:embed="rId1"/></p:blipFill><p:spPr><a:xfrm><a:ext cx="1828800" cy="1828800"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sld>`,
			),
			'ppt/media/image1.png': bigPng,
		});

		const result = await compressPackagePictures(pptx, { targetPpi: 150 });
		expect(result.report.rewritten).toHaveLength(1);
		expect(result.report.rewritten[0]?.newPartName).toBe('ppt/media/image1.jpg');
		expect(result.report.rewritten[0]?.widthAfter).toBe(300);
	});

	it('scans part names with many repeated /_rels/ segments in linear time', async () => {
		const enc = (s: string) => new TextEncoder().encode(s);
		const repeated = `xl/_rels/${'a/_rels/'.repeat(600)}noext`;
		const pkg = zipSync({
			'[Content_Types].xml': enc(
				`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`,
			),
			[repeated]: enc('ignored'),
		});
		const start = performance.now();
		const result = await compressPackagePictures(pkg, { targetPpi: 150 });
		expect(performance.now() - start).toBeLessThan(500);
		expect(result.report.rewritten).toEqual([]);
	});
});

describe('compressing one picture (Word and the editors)', () => {
	it('sizes the target from the drawn size, the crop and the choice to delete it', () => {
		const drawn = { widthInches: 2, heightInches: 1 };
		expect(pictureTargetPixels(drawn, undefined, 150, false)).toEqual({
			maxWidthPx: 300,
			maxHeightPx: 150,
		});
		// A kept crop leaves half of the image showing: the whole image needs twice the pixels.
		expect(pictureTargetPixels(drawn, [0.25, 0, 0.25, 0], 150, false).maxWidthPx).toBe(600);
		// A deleted crop is measured on what is left.
		expect(pictureTargetPixels(drawn, [0.25, 0, 0.25, 0], 150, true).maxWidthPx).toBe(300);
		expect(pictureTargetPixels(undefined, undefined, 150, false).maxWidthPx).toBe(Infinity);
		// A crop that cannot be deleted (it adds room on one side) is measured as a kept one.
		expect(pictureTargetPixels(drawn, [0.5, 0, 0, -0.1], 150, true).maxWidthPx).toBe(600);
	});

	it('keeps an opaque PNG a PNG when asked, and never makes it larger', async () => {
		const png = makeLargeOpaquePng(200, 100);
		const request = { drawn: { widthInches: 1, heightInches: 0.5 }, targetPpi: 50 };
		const jpeg = await compressPictureBytes(png, 'image/png', request);
		expect(jpeg).toMatchObject({ status: 'compressed', mimeType: 'image/jpeg' });
		const kept = await compressPictureBytes(png, 'image/png', { ...request, keepFormat: true });
		expect(kept).toMatchObject({ status: 'compressed', mimeType: 'image/png', width: 50 });
		const same = await compressPictureBytes(png, 'image/png', {
			drawn: { widthInches: 10, heightInches: 5 },
			targetPpi: 96,
			keepFormat: true,
		});
		expect(same).toEqual({ status: 'skipped', reason: 'not-smaller' });
	});

	it('keeps transparency and deletes a crop so the visible part is what is stored', async () => {
		const out = await compressPictureBytes(makeTransparentPng(120, 80), 'image/png', {
			drawn: { widthInches: 0.6, heightInches: 0.8 },
			crop: [0.5, 0, 0, 0],
			targetPpi: 50,
			deleteCrop: true,
			keepFormat: true,
		});
		expect(out).toMatchObject({ status: 'compressed', mimeType: 'image/png', deletedCrop: true });
		if (out.status === 'compressed') expect(out.width).toBeLessThanOrEqual(60);
	});

	it('skips vector pictures and animated GIFs', async () => {
		const request = { targetPpi: 96 };
		expect(await compressPictureBytes(new Uint8Array([60]), 'image/svg+xml', request)).toEqual({
			status: 'skipped',
			reason: 'vector',
		});
		expect(await compressPictureBytes(makeAnimatedGif(), 'image/gif', request)).toEqual({
			status: 'skipped',
			reason: 'animated-gif',
		});
	});
});
