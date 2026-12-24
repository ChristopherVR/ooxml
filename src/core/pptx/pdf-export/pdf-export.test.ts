import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import type { PptxData, PptxSlide } from '../core/types';
import { PptxHandler } from '../index';
import { readFile } from 'node:fs/promises';
import { exportPptxPdf } from './index';

function slide(slideNumber: number, label: string): PptxSlide {
	return {
		id: `slide-${slideNumber}`,
		rId: `rId${slideNumber}`,
		slideNumber,
		elements: [
			{
				type: 'text',
				id: 'title',
				placeholderType: 'title',
				x: 20,
				y: 20,
				width: 500,
				height: 60,
				text: label,
				textStyle: { fontFamily: 'Arial', fontSize: 24 },
			},
		],
	};
}

it('writes deck-sized selectable pages, bookmarks, and internal shape links', async () => {
	const first = slide(1, 'First slide');
	first.elements[0]!.actionClick = { targetSlideIndex: 2 };
	const data: PptxData = {
		width: 960,
		height: 540,
		slides: [first, { ...slide(2, 'Hidden heading'), hidden: true }, slide(3, 'Third slide')],
	};
	const { bytes, report } = await exportPptxPdf(data);
	const pdf = await openPdf(bytes);
	const page = await pdf.page(0);
	expect(report.pages).toBe(2);
	expect(report.omitted).toEqual([]);
	expect(page).toMatchObject({ width: 720, height: 405 });
	expect(page.spans.map((span) => span.text).join('')).toBe('First slide');
	expect(page.spans[0]?.fontSize).toBeCloseTo(18);
	expect(page.links[0]).toMatchObject({ page: 1 });
	expect(pdf.outline.map((item) => item.title)).toEqual(['First slide', 'Third slide']);
	expect(
		(await exportPptxPdf(data, { includeHidden: true, slides: { from: 1, to: 2 } })).report.pages,
	).toBe(2);
});

it('adds links around only the linked runs in a partially linked text box', async () => {
	const { handler, createSlide } = await PptxHandler.create();
	const first = createSlide('Blank').addText(
		[
			{ text: 'Unlinked then ' },
			{ text: 'External link', style: { link: { url: 'https://example.com/range' } } },
			{ text: ' and ' },
			{ text: 'Internal link', style: { link: { slideIndex: 1 } } },
		],
		{ x: 40, y: 40, width: 600, height: 80 },
	);
	const next = createSlide('Blank').addText('Target');
	const buffer = await handler.save([first.build(), next.build()]);
	const data = await new PptxHandler().load(new Uint8Array(buffer).buffer);
	const { bytes } = await exportPptxPdf(data);
	const page = await (await openPdf(bytes)).page(0);
	const external = page.spans.find(({ text }) => text === 'External link')!;
	const internal = page.spans.find(({ text }) => text === 'Internal link')!;
	expect(page.links).toEqual([
		expect.objectContaining({ uri: 'https://example.com/range' }),
		expect.objectContaining({ page: 1 }),
	]);
	expect(page.links[0]!.x).toBeCloseTo(external.x, 1);
	expect(page.links[0]!.width).toBeCloseTo(external.width, 1);
	expect(page.links[1]!.x).toBeCloseTo(internal.x, 1);
	expect(page.links[1]!.width).toBeCloseTo(internal.width, 1);
});

it('paints selectable categories, ticks, and legend labels on an embedded column chart', async () => {
	const deck = new Uint8Array(
		await readFile(new URL('../__tests__/fixtures/e2e/chart-gallery.pptx', import.meta.url)),
	);
	const data = await new PptxHandler().load(deck.buffer);
	const index = data.slides.findIndex((slide) =>
		slide.elements.some((element) => element.type === 'chart'),
	);
	expect(index).toBeGreaterThanOrEqual(0);
	const { bytes, report } = await exportPptxPdf(data, { slides: [index] });
	const page = await (await openPdf(bytes)).page(0);
	expect(report.omitted).toEqual([]);
	expect(report.notes).toContain('Chart layout and formatting can differ from PowerPoint.');
	expect(page.spans.map((span) => span.text)).toEqual(
		expect.arrayContaining(['Clustered Bar', 'Q1', 'Q2', 'Q3', 'Q4', 'Revenue', 'Cost', '0', '50']),
	);
	expect(page.rules.length).toBeGreaterThan(2);
	expect(page.images).toEqual([]);
});

it('loads embedded pictures on demand and reuses their original-resolution pixels', async () => {
	const deck = new Uint8Array(
		await readFile(new URL('../__tests__/fixtures/e2e/merge-crop.pptx', import.meta.url)),
	);
	const handler = new PptxHandler();
	const data = await handler.load(deck.buffer);
	const slide = data.slides[0]!;
	const picture = slide.elements.find((element) => element.type === 'picture');
	if (!picture) throw new Error('Expected an embedded picture in the fixture');
	const pictures = [picture, { ...picture, id: 'same-picture', x: 0, y: 0 }];
	slide.elements.push(pictures[1]!);
	expect(pictures.every((picture) => picture.imageData === undefined)).toBe(true);
	expect((await exportPptxPdf(data)).report.omitted).toEqual([
		{ kind: 'picture', reason: 'Only a placeholder was available.', slides: [1] },
	]);

	const loaded: string[] = [];
	const { bytes, report } = await exportPptxPdf(data, {
		loadImage: (path) => {
			loaded.push(path);
			return handler.getMediaArrayBuffer(path);
		},
	});
	const page = await (await openPdf(bytes)).page(0, { images: true });
	expect(loaded).toEqual(['ppt/media/image1.png']);
	expect(report.omitted).toEqual([]);
	expect(page.images.map(({ pixelWidth, pixelHeight }) => [pixelWidth, pixelHeight])).toEqual([
		[200, 120],
		[200, 120],
	]);
	expect(pictures.every((picture) => picture.imageData === undefined)).toBe(true);
});

it('maps the cropped source into the original picture frame', async () => {
	const deck = new Uint8Array(
		await readFile(new URL('../__tests__/fixtures/e2e/roundrect-crop.pptx', import.meta.url)),
	);
	const handler = new PptxHandler();
	const data = await handler.load(deck.buffer);
	const picture = data.slides[0]!.elements.find((element) => element.type === 'picture');
	if (!picture) throw new Error('Expected an embedded picture in the fixture');
	picture.cropLeft = 0.1;
	picture.cropTop = 0.2;
	const { bytes, report } = await exportPptxPdf(data, {
		loadImage: (path) => handler.getMediaArrayBuffer(path),
	});
	const page = await (await openPdf(bytes)).page(0, { images: true });
	expect(report.omitted).toEqual([]);
	expect(page.images).toHaveLength(1);
	const image = page.images[0]!;
	// The reader gives what the round frame leaves, in whole pixels of the source (5 pt wide here).
	expect(Math.abs(image.x - 40)).toBeLessThanOrEqual(5.001);
	expect(Math.abs(image.x + image.width - 440)).toBeLessThanOrEqual(5.001);

	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	expect(content).toContain('0 0 533.333333 300 re\nW n');
	// The file holds the whole source, placed at x -60 pt and 1000 pt wide behind the frame.
	expect(content).toContain(
		'2.5 0 0 1.25 -133.333333 -75 cm\nq\n533.333333 0 0 -300 0 300 cm\n/Im0 Do',
	);
	const resources = await document.dict(document.pages[0]?.dict.get('Resources'));
	const pictures = await document.dict(resources?.get('XObject'));
	const source = await document.resolve(pictures?.get('Im0'));
	if (!(source instanceof PdfStream)) throw new Error('Expected the exported picture');
	expect([source.dict.get('Width'), source.dict.get('Height')]).toEqual([200, 120]);
	expect(content).toMatch(/ c\n[^]*?W n\n/);
});

it('reports unsafe or rejected picture paths and keeps the rest of the slide', async () => {
	const first = slide(1, 'Visible slide');
	const missing = 'ppt/media/missing.png';
	for (const [i, imagePath] of [
		'../outside.png',
		'ppt/./image.png',
		'ppt\\media/image.png',
		'ppt/media/\u0001image.png',
		'ppt/%2e%2e/image.png',
		'https://example.invalid/image.png',
		missing,
		missing,
	].entries()) {
		first.elements.push({
			type: 'picture',
			id: `picture-${i}`,
			imagePath,
			x: 0,
			y: 100,
			width: 30,
			height: 30,
		});
	}
	const requested: string[] = [];
	const { bytes, report } = await exportPptxPdf(
		{ width: 960, height: 540, slides: [first] },
		{
			loadImage: async (path) => {
				requested.push(path);
				throw new Error('Missing part');
			},
		},
	);
	expect(requested).toEqual([missing]);
	expect(report.omitted).toEqual([
		{ kind: 'picture', reason: 'Only a placeholder was available.', slides: [1] },
	]);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toContain('Visible slide');
});

it('writes bookmarks from XML placeholders and resolves fields against the exported slide', async () => {
	const deck = new Uint8Array(
		await readFile(new URL('../__tests__/fixtures/e2e/header-footer-shows.pptx', import.meta.url)),
	);
	const data = await new PptxHandler().load(deck.buffer);
	data.firstSlideNumber = 20;
	const activeSlide = data.slides[2]!;
	for (const element of activeSlide.elements) {
		if (element.type === 'text' && element.placeholderType === 'title') {
			element.rawXml = {
				...element.rawXml,
				'p:nvSpPr': { 'p:nvPr': { 'p:ph': { '@_type': 'title' } } },
			};
			delete element.placeholderType;
		}
	}
	const pdf = await openPdf(
		(await exportPptxPdf(data, { slides: [2], now: new Date(2025, 0, 3) })).bytes,
	);
	const text = (await pdf.page(0)).spans.map((span) => span.text);
	expect(text).toEqual(expect.arrayContaining(['Gamma Slide', 'Fixture Footer', '22', '1/3/2025']));
	expect(pdf.outline.map(({ title }) => title)).toEqual(['Gamma Slide']);
});

it('reports a video with no poster while keeping the rest of the slide', async () => {
	const first = slide(1, 'Text beside the video');
	first.elements.push({
		type: 'media',
		id: 'video',
		mediaType: 'video',
		mediaPath: 'media/video.mp4',
		x: 100,
		y: 100,
		width: 50,
		height: 50,
	});
	const { bytes, report } = await exportPptxPdf({ slides: [first], width: 960, height: 540 });
	expect(report.omitted).toEqual([
		{ kind: 'media', reason: 'Only a placeholder was available.', slides: [1] },
	]);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map((span) => span.text).join(' ')).toContain('Text beside the video');
});

it('exports notes and packs slides into handout pages without rasterising them', async () => {
	const data: PptxData = {
		width: 960,
		height: 540,
		notesWidthEmu: 8 * 914400,
		notesHeightEmu: 10 * 914400,
		slides: [
			{ ...slide(1, 'A slide'), notes: 'Read the notes.' },
			slide(2, 'Next slide'),
			slide(3, 'Last slide'),
		],
	};
	const notes = await openPdf((await exportPptxPdf(data, { slides: [0], layout: 'notes' })).bytes);
	const page = await notes.page(0);
	expect(page).toMatchObject({ width: 576, height: 720 });
	expect(page.spans.map((span) => span.text).join(' ')).toContain('Read the notes.');
	const handout = await openPdf((await exportPptxPdf(data, { layout: { handouts: 2 } })).bytes);
	expect(handout.pageCount).toBe(2);
	expect((await handout.page(0)).images).toEqual([]);
	expect((await handout.page(0)).spans.map((span) => span.text).join(' ')).toContain('Next slide');
});
