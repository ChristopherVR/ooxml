import { PdfCMap } from '../../../pdf/cmap';
import type { SecurityCase } from '../case';

// Each range is capped at 65,536 codes, but a 110 KB stream of 3,000 of them still expanded to
// 200 million entries: the reader's time grew with the product of the two.
export const cases: readonly SecurityCase[] = [
	{
		name: 'thousands of full CMap ranges are expanded only up to a total budget',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const body = `3000 begincidrange\n${'<0000> <FFFF> 0\n'.repeat(3000)}endcidrange\n`;
			return { first: PdfCMap.parse(new TextEncoder().encode(body)).cid.get(5) };
		},
		expected: { first: 5 },
	},
];
