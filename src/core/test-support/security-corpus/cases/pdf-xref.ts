import { openPdf } from '../../../pdf/index';
import { xrefStreamPdf } from '../../../pdf/test-support/xref-stream-pdf';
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
];
