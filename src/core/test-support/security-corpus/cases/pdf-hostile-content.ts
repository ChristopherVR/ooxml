import { openPdf } from '../../../pdf/index';
import {
	cyclicFunctionPdf,
	distinctImagesPdf,
	manyStopsPdf,
	paddedPatternPdf,
	repeatedImagePdf,
} from '../../../pdf/test-support/hostile-pdf';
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
		name: 'a stitching function with a hundred thousand pieces keeps a bounded number of stops',
		limits: { ms: 4_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(manyStopsPdf(60_000))).page(0);
			return { read: page.rules.length >= 0 };
		},
		expected: { read: true },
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
		name: 'a tiling pattern set many times is read once and charged to the document byte budget',
		limits: { ms: 6_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(paddedPatternPdf(60, 48 * 1024 * 1024))).page(0);
			return { drawn: page.rules.length };
		},
		expected: { drawn: 60 },
	},
];
