import { PdfDocument } from '../../../pdf/document';
import { openPdf } from '../../../pdf/index';
import { readPdfShading } from '../../../pdf/shading';
import {
	cyclicFunctionPdf,
	distinctImagesPdf,
	lzwContentPdf,
	lzwNoClearBytes,
	manyTinyTextPdf,
	manyStopsPdf,
	paddedPatternPdf,
	repeatedImagePdf,
} from '../../../pdf/test-support/hostile-pdf';
import {
	flateJpegBombsPdf,
	hugeArrayShadingPdf,
	sharedFunctionShadingsPdf,
	sharedImagePagesPdf,
} from '../../../pdf/test-support/shared-image-pdf';
import type { SecurityCase } from '../case';

// Shadings, tiling patterns, images, LZW streams and text runs each cost work in proportion to
// what a few kilobytes of file can name, not to the file: a function that lists itself never
// ends, a pattern set a million times inflates again each time. The reader bounds each one.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a stitching function that lists itself is cut off at a nesting depth',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(cyclicFunctionPdf())).page(0);
			return { read: page.spans.length === 0 };
		},
		expected: { read: true },
	},
	{
		name: 'a stitching function with sixty thousand pieces keeps a bounded number of stops',
		limits: { ms: 4_000, heapMb: 256 },
		async run() {
			const document = await PdfDocument.open(manyStopsPdf(60_000));
			const shadings = await document.dict(document.pages[0]!.resources.get('Shading'));
			const identity: [number, number, number, number, number, number] = [1, 0, 0, 1, 0, 0];
			const gradient = await readPdfShading(document, shadings?.get('S1'), identity, identity);
			return { bounded: (gradient?.stops.length ?? 0) <= 260 };
		},
		expected: { bounded: true },
	},
	{
		name: 'a hundred shadings that share one cyclic 256-piece function read it once',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(sharedFunctionShadingsPdf(100))).page(0);
			return { read: page.spans.length === 0 };
		},
		expected: { read: true },
	},
	{
		name: 'a shading function whose Domain, C0 and C1 are one array of 200000 numbers is cut short',
		limits: { ms: 2_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(hugeArrayShadingPdf(200_000))).page(0);
			return { read: page.spans.length === 0 };
		},
		expected: { read: true },
	},
	{
		name: 'JPEG images behind a Flate filter that inflate to 60 MiB each stop at a byte budget',
		limits: { ms: 8_000, heapMb: 900 },
		async run() {
			const page = await (await openPdf(flateJpegBombsPdf(12, 60 * 1024 * 1024))).page(0);
			const kept = page.images.reduce((sum, image) => sum + (image.data?.length ?? 0), 0);
			return { capped: kept < 400 * 1024 * 1024, refused: page.images.at(-1)?.format };
		},
		expected: { capped: true, refused: 'unsupported' },
	},
	{
		name: 'forty pages that draw one 6000 by 6000 image decode it once',
		limits: { ms: 8_000, heapMb: 900 },
		async run() {
			const pdf = await openPdf(sharedImagePagesPdf(40, 6000));
			let drawn = 0;
			for (let page = 0; page < 40; page++)
				drawn += (await pdf.page(page)).images.filter((image) => image.format === 'png').length;
			return { drawn };
		},
		expected: { drawn: 40 },
	},
	{
		name: 'one image drawn many times is decoded once',
		limits: { ms: 6_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(repeatedImagePdf(400, 3000))).page(0);
			return {
				images: page.images.length,
				png: page.images.every((image) => image.format === 'png'),
			};
		},
		expected: { images: 400, png: true },
	},
	{
		name: 'a page of many large distinct images stops at its picture budget',
		limits: { ms: 20_000, heapMb: 1024 },
		async run() {
			const page = await (await openPdf(distinctImagesPdf(12, 4000))).page(0);
			const refused = page.images.filter((image) => image.format === 'unsupported').length;
			return { refused: refused > 0, drawn: page.images.length };
		},
		expected: { refused: true, drawn: 12 },
	},
	{
		name: 'an LZW stream that never clears its table keeps at most 4096 entries',
		limits: { ms: 3_000, heapMb: 160 },
		async run() {
			const pdf = await openPdf(lzwContentPdf(lzwNoClearBytes(9_000_000)));
			return { page: (await pdf.page(0)).spans.length };
		},
		expected: { page: 0 },
	},
	{
		name: 'a page of one and a half million one-letter text operators lists a bounded number of spans',
		limits: { ms: 6_000, heapMb: 200 },
		async run() {
			const page = await (await openPdf(manyTinyTextPdf(1_500_000))).page(0);
			return {
				capped: page.spans.length < 1_500_000,
				said: page.notes?.includes('The page shows too much text; the rest was not read.'),
			};
		},
		expected: { capped: true, said: true },
	},
	{
		name: 'a tiling pattern set many times is read once and charged to the document byte budget',
		limits: { ms: 6_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(paddedPatternPdf(60, 48 * 1024 * 1024))).page(0);
			return { drawn: page.rules.length };
		},
		expected: { drawn: 60 },
	},
];
