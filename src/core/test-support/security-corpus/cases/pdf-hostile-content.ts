import JSZip from 'jszip';
import { convertPdf } from '../../../docx/pdf-import/import';
import { PdfDocument } from '../../../pdf/document';
import { openPdf } from '../../../pdf/index';
import { readPdfShading } from '../../../pdf/shading';
import {
	cyclicFunctionPdf,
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
	sharedAbbreviatedJpegPagesPdf,
	sharedFlateJpegPagesPdf,
	sharedImagePagesPdf,
	unreadableImagePagesPdf,
	unreadableImagesPagePdf,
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
		name: 'one Flate wrapped JPEG bomb shared by many pages is kept once',
		limits: { ms: 8_000, heapMb: 900 },
		async run() {
			const pdf = await openPdf(sharedFlateJpegPagesPdf(40, 60 * 1024 * 1024));
			const copies = new Set<unknown>();
			for (let page = 0; page < 40; page++)
				for (const image of (await pdf.page(page)).images) copies.add(image.data);
			return { copies: copies.size };
		},
		expected: { copies: 1 },
	},
	{
		name: 'one Flate wrapped JPEG bomb drawn many times on a page is kept once',
		limits: { ms: 8_000, heapMb: 900 },
		async run() {
			const page = await (await openPdf(sharedFlateJpegPagesPdf(1, 60 * 1024 * 1024, 200))).page(0);
			return { copies: new Set(page.images.map((image) => image.data)).size };
		},
		expected: { copies: 1 },
	},
	{
		name: 'a Flate then DCT image refused on every page is not inflated again past the allowance',
		// The allowance (256 MiB of inflated JPEG) is itself the work: inflating it takes about a
		// second here, so the limit leaves room for a slower runner instead of a smaller input; a build that
		// inflates on every page takes about 16 s.
		limits: { ms: 6_000, heapMb: 900 },
		async run() {
			const pdf = await openPdf(sharedAbbreviatedJpegPagesPdf(60, 60 * 1024 * 1024));
			let refused = 0;
			for (let page = 0; page < 60; page++)
				refused += (await pdf.page(page)).images.filter(
					(image) => image.format === 'unsupported',
				).length;
			return { refused };
		},
		expected: { refused: 60 },
	},
	{
		name: 'a document writes one media part for a bomb drawn on many pages',
		limits: { ms: 10_000, heapMb: 900 },
		async run() {
			const { docx } = await convertPdf(sharedFlateJpegPagesPdf(8, 20 * 1024 * 1024));
			const zip = await JSZip.loadAsync(docx);
			return { parts: Object.keys(zip.files).filter((name) => name.includes('pdf-image')).length };
		},
		expected: { parts: 1 },
	},
	{
		// Pictures are charged by the size they claim before their samples are read, so eight
		// pages of 6000 by 6000 claims (about 36 million pixels each) reach the document allowance
		// without decoding any of them (a 2 billion allowance, the earlier one, takes more than eight);
		// the unit tests decode real pictures to the same stop.
		name: 'many distinct large images, one per page, stop at the document picture budget',
		limits: { ms: 4_000, heapMb: 512 },
		async run() {
			const pdf = await openPdf(unreadableImagePagesPdf(8, 6000));
			const reasons = new Set<string | undefined>();
			for (let page = 0; page < 8; page++)
				for (const image of (await pdf.page(page)).images) reasons.add(image.reason);
			return { reasons: [...reasons].sort() };
		},
		expected: {
			reasons: [
				'its sample size is not supported',
				'the page has more picture data than can be read',
			],
		},
	},
	{
		name: 'forty pages that draw one 2000 by 2000 image decode it once',
		limits: { ms: 8_000, heapMb: 900 },
		async run() {
			const pdf = await openPdf(sharedImagePagesPdf(40, 2000));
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
		limits: { ms: 4_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(unreadableImagesPagePdf(12, 6000))).page(0);
			return {
				reasons: [...new Set(page.images.map((image) => image.reason))].sort(),
				drawn: page.images.length,
			};
		},
		expected: {
			reasons: [
				'its sample size is not supported',
				'the page has more picture data than can be read',
			],
			drawn: 12,
		},
	},
	{
		name: 'an LZW stream that never clears its table keeps at most 4096 entries',
		limits: { ms: 3_000, heapMb: 160 },
		async run() {
			const pdf = await openPdf(lzwContentPdf(lzwNoClearBytes(1_000_000)));
			return { page: (await pdf.page(0)).spans.length };
		},
		expected: { page: 0 },
	},
	{
		name: 'a page of 600000 one-letter text operators lists a bounded number of spans',
		// The page lists at most 500000 spans, so the input needs a few more operators than that;
		// reading them is the work, about two seconds here.
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(manyTinyTextPdf(600_000))).page(0);
			return {
				capped: page.spans.length < 600_000,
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
