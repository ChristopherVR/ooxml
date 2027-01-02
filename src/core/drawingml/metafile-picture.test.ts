import { readFile } from 'node:fs/promises';
import { svgTreeToString, type SvgNode } from 'emf-converter';
import { describe, expect, it } from 'vitest';
import {
	convertSvgPage,
	drawSvgSubtree,
	parseSvgMarkup,
	pdfPictureResource,
	PdfVectorPage,
} from '../pdf/write';
import {
	convertMetafilePicture,
	isMetafilePicture,
	prepareMetafileSvg,
	stripEmfPngPadding,
} from './metafile-picture';
import { textEmf } from './test-support/text-emf';

function emfHeader(records: number): Uint8Array {
	const bytes = new Uint8Array(108);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 1, true);
	view.setUint32(40, 0x464d4520, true);
	view.setUint32(52, records, true);
	return bytes;
}

function wmfHeader(placeable: boolean): Uint8Array {
	const offset = placeable ? 22 : 0;
	const bytes = new Uint8Array(offset + 24);
	const view = new DataView(bytes.buffer);
	if (placeable) view.setUint32(0, 0x9ac6cdd7, true);
	view.setUint16(offset, 1, true);
	view.setUint16(offset + 2, 9, true);
	view.setUint16(offset + 4, 0x0300, true);
	view.setUint32(offset + 6, 12, true);
	return bytes;
}

import { encodePng } from './raster-encode';

describe('metafile SVG image resources', () => {
	const bytes = encodePng(1, 1, Uint8Array.of(20, 40, 60));
	const png = Buffer.from(bytes).toString('base64');
	const tree = (): SvgNode => ({
		tag: 'svg',
		attrs: { xmlns: 'http://www.w3.org/2000/svg' },
		children: [
			{ tag: 'image', attrs: { href: `data:image/png;base64,${png}` } },
			{ tag: 'text', attrs: {}, text: 'Example header' },
		],
	});

	it('externalizes an ordinary logo while keeping the text in compact SVG', () => {
		const result = prepareMetafileSvg(tree(), svgTreeToString, 'word-', {
			markup: 145,
			raster: png.length,
			pixels: 1,
		});
		expect(result?.markup).toContain('<text>Example header</text>');
		expect(result?.markup).toContain('href="data:image/x-ooxml-pdf-metafile-raster,word-0"');
		expect(result?.markup).not.toContain(png);
		expect([...result!.images]).toEqual([
			['data:image/x-ooxml-pdf-metafile-raster,word-0', { mime: 'image/png', bytes }],
		]);
	});

	it('writes actual PDF text and retains the logo as its own image', async () => {
		const header = tree();
		header.children![0]!.attrs.width = 8;
		header.children![0]!.attrs.height = 8;
		header.children![1]!.attrs.y = 12;
		const limit = svgTreeToString(header).length - 20;
		expect(svgTreeToString(header).length).toBeGreaterThan(limit);

		const prepared = prepareMetafileSvg(header, svgTreeToString, 'word-', {
			markup: limit,
			raster: png.length,
			pixels: 1,
		})!;
		const imageResources = new Map(
			Array.from(prepared.images, ([href, image]) => [href, pdfPictureResource(image.bytes)!]),
		);
		const page = new PdfVectorPage(100, 50);
		const svg = (await parseSvgMarkup(prepared.markup))!;
		drawSvgSubtree(page, svg, imageResources);
		expect(page.content).toContain('(Example header) Tj');
		expect(page.images.get('Im0')).toMatchObject({ width: 1, height: 1 });
	});

	it('budgets the sum of staged pixels before painting', () => {
		const logoAndText = tree();
		logoAndText.children!.push({ tag: 'image', attrs: { href: `data:image/png;base64,${png}` } });
		expect(
			prepareMetafileSvg(logoAndText, svgTreeToString, 'word-', {
				markup: 300,
				raster: 2 * png.length,
				pixels: 1,
			}),
		).toBeUndefined();
	});

	it('retains independent raster and structural limits', () => {
		expect(
			prepareMetafileSvg(tree(), svgTreeToString, 'word-', {
				markup: 145,
				raster: png.length - 1,
				pixels: 1,
			}),
		).toBeUndefined();
		expect(
			prepareMetafileSvg(tree(), svgTreeToString, 'word-', {
				markup: 100,
				raster: 250,
				pixels: 1,
			}),
		).toBeUndefined();
	});
});

describe('isMetafilePicture', () => {
	it('recognises EMF, WMF and placeable WMF headers', () => {
		expect(isMetafilePicture(emfHeader(3))).toBe(true);
		expect(isMetafilePicture(wmfHeader(false))).toBe(true);
		expect(isMetafilePicture(wmfHeader(true))).toBe(true);
	});

	it('rejects other bytes and metafiles over the record budget', () => {
		expect(isMetafilePicture(new Uint8Array(120))).toBe(false);
		expect(isMetafilePicture(Uint8Array.of(0x89, 0x50, 0x4e, 0x47))).toBe(false);
		expect(isMetafilePicture(emfHeader(12_001))).toBe(false);
	});

	it('bounds EMF input bytes independently of its record count', () => {
		const tooLarge = new Uint8Array(16 * 1024 * 1024 + 4);
		tooLarge.set(emfHeader(3));
		expect(isMetafilePicture(tooLarge)).toBe(false);
	});
});

it('strips the zero padding GDI+ writes after a PNG end chunk', () => {
	const end = [0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82];
	const padded = Uint8Array.from([1, 2, ...end, 0, 0]);
	expect([...stripEmfPngPadding(padded, 'image/png')]).toEqual([1, 2, ...end]);
	expect(stripEmfPngPadding(padded, 'image/jpeg')).toBe(padded);
});

/** Little-endian fields: [bytes per field, value] pairs, then `tail`. */
function fields(values: [2 | 4 | 'f', number][], tail: Uint8Array = new Uint8Array()): Uint8Array {
	const size = values.reduce((total, [kind]) => total + (kind === 2 ? 2 : 4), 0);
	const bytes = new Uint8Array(size + tail.length);
	const view = new DataView(bytes.buffer);
	let offset = 0;
	for (const [kind, value] of values) {
		if (kind === 2) view.setUint16(offset, value, true);
		else if (kind === 'f') view.setFloat32(offset, value, true);
		else view.setUint32(offset, value >>> 0, true);
		offset += kind === 2 ? 2 : 4;
	}
	bytes.set(tail, size);
	return bytes;
}

/** UTF-16LE text padded to four bytes. */
function utf16(text: string): Uint8Array {
	const bytes = new Uint8Array(Math.ceil(text.length / 2) * 4);
	for (let index = 0; index < text.length; index++) bytes[index * 2] = text.charCodeAt(index);
	return bytes;
}

function concat(...parts: Uint8Array[]): Uint8Array {
	const bytes = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
	let offset = 0;
	for (const part of parts) {
		bytes.set(part, offset);
		offset += part.length;
	}
	return bytes;
}

/** An EMF+ record of `type`, with its 12-byte header. */
function plusRecord(type: number, flags: number, data: Uint8Array): Uint8Array {
	return fields(
		[
			[2, type],
			[2, flags],
			[4, 12 + data.length],
			[4, data.length],
		],
		data,
	);
}

/** An EMF whose only drawing is one EMF+ DrawString of `text` in black 16 px Liberation Sans. */
function emfPlusText(text: string): Uint8Array {
	const family = 'Liberation Sans';
	const plus = concat(
		plusRecord(
			0x4001,
			0,
			fields([
				[4, 0xdbc01002],
				[4, 1],
				[4, 96],
				[4, 96],
			]),
		),
		plusRecord(
			0x4008,
			0x0600,
			fields(
				[
					[4, 0xdbc01002],
					['f', 16],
					[4, 2],
					[4, 0],
					[4, 0],
					[4, family.length],
				],
				utf16(family),
			),
		),
		plusRecord(
			0x401c,
			0x8000,
			fields(
				[
					[4, 0xff000000],
					[4, 1],
					[4, text.length],
					['f', 10],
					['f', 10],
					['f', 100],
					['f', 40],
				],
				utf16(text),
			),
		),
		plusRecord(0x4002, 0, new Uint8Array()),
	);
	const comment = fields(
		[
			[4, 70],
			[4, 16 + plus.length],
			[4, 4 + plus.length],
			[4, 0x2b464d45],
		],
		plus,
	);
	const eof = fields([
		[4, 14],
		[4, 20],
		[4, 0],
		[4, 16],
		[4, 20],
	]);
	const header = new Uint8Array(88);
	const view = new DataView(header.buffer);
	for (const [offset, value] of [
		[0, 1],
		[4, 88],
		[16, 120],
		[20, 60],
		[32, 3175],
		[36, 1587],
		[40, 0x464d4520],
		[44, 0x10000],
		[48, 88 + comment.length + eof.length],
		[52, 3],
		[72, 1920],
		[76, 1080],
		[80, 508],
		[84, 286],
	] as const)
		view.setUint32(offset, value, true);
	view.setUint16(56, 1, true);
	return concat(header, comment, eof);
}

it('replays a picture whose EMF+ text has a line of spaces within the time budget', async () => {
	const font = new Uint8Array(
		await readFile(
			new URL(
				'../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
				import.meta.url,
			),
		),
	);
	const request = { width: 240, height: 120, fonts: [font], idPrefix: 'blank-line-' };
	const text = await convertMetafilePicture(emfPlusText('Ab'), request);
	expect(text && 'raster' in text && text.raster.width).toBeGreaterThan(0);
	// emf-converter before 5.0.9 laid a line of spaces out forever with font files: about 4 s
	// and 3.5 GB of heap before the array it grew overflowed (#749).
	const started = performance.now();
	await convertMetafilePicture(emfPlusText(' '), request);
	expect(performance.now() - started).toBeLessThan(1500);
});

it('writes a text with recorded letter widths once, and a PDF keeps the widths', async () => {
	const result = await convertMetafilePicture(textEmf('KC11', [60, 60, 60, 60]), {
		width: 400,
		height: 100,
		idPrefix: 'spaced-',
		vector: async (markup) => markup,
	});
	const markup = result && 'vector' in result ? result.vector : '';
	expect(markup.match(/<text /gu)).toHaveLength(1);
	expect(markup).toContain('>KC11</text>');
	const { page } = convertSvgPage((await parseSvgMarkup(markup))!, 400, 100, new Map());
	expect(page?.content).toMatch(
		/1 0 0 -1 10 [\d.]+ Tm 0 Tc 0 Tw \(K\) Tj 60 0 Td \(C\) Tj 60 0 Td \(1\) Tj 60 0 Td \(1\) Tj ET/u,
	);
});
