import { openPdf } from '../../../pdf/index';
import { cidFontPdf } from '../../../pdf/test-support/cid-font-pdf';
import type { SecurityCase } from '../case';

// Each /W range is limited to 65,536 CIDs, but a font with thousands of them assigned a width to
// each CID of each: a 50 KB array took the reader minutes.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a CID font /W array of thousands of full ranges assigns widths only up to a budget',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(cidFontPdf('1 65536 500 '.repeat(4_000)))).page(0);
			return { text: page.spans.length > 0 };
		},
		expected: { text: true },
	},
];
