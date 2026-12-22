import { openPdf } from '../../../pdf/index';
import { xrefStreamPdf } from '../../../pdf/test-support/xref-stream-pdf';
import {
	kidsAtOneObjectPdf,
	selfHeldStreamPdf,
	trailersPdf,
} from '../../../pdf/test-support/hostile-objects';
import type { SecurityCase } from '../case';

// A cross-reference stream whose rows are zero bytes wide and whose /Index claims fifty million
// of them: a 300-byte file made the reader build fifty million entries (31 s and 5.5 GB).
export const cases: readonly SecurityCase[] = [
	{
		name: 'a cross-reference stream of zero-width rows does not create the entries it counts',
		limits: { ms: 3_000, heapMb: 128 },
		async run() {
			const reader = await openPdf(xrefStreamPdf('0 0 0', '0 50000000'));
			return { pages: reader.pageCount };
		},
		expected: { pages: 0 },
	},
	{
		name: 'a cross-reference stream with negative field widths is ignored, not looped over',
		limits: { ms: 3_000, heapMb: 128 },
		async run() {
			const reader = await openPdf(xrefStreamPdf('-5 10 -5', '0 2000000000'));
			return { pages: reader.pageCount };
		},
		expected: { pages: 0 },
	},
	{
		// 30 s before: each of the 100 pages parsed the whole object, then found the number wrong.
		name: 'a hundred page references to one megabyte object under another number read none of it',
		limits: { ms: 3_000, heapMb: 256 },
		run: async () => (await openPdf(kidsAtOneObjectPdf(100, 500_000))).pageCount,
		expected: 0,
	},
	{
		name: 'an object stream that lies in itself, or whose filter does, is not waited for',
		limits: { ms: 1_000, heapMb: 128 },
		run: async () => [
			(await openPdf(selfHeldStreamPdf(false))).pageCount,
			(await openPdf(selfHeldStreamPdf(true))).pageCount,
		],
		expected: [0, 0],
	},
	{
		name: 'a hundred thousand trailers that each start within the one before are read once',
		limits: { ms: 3_000, heapMb: 256 },
		run: async () => (await openPdf(trailersPdf(100_000))).pageCount,
		expected: 0,
	},
];
