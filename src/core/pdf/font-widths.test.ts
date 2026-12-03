import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { cidFontPdf } from './test-support/cid-font-pdf';

const read = async (widths: string) => (await (await openPdf(cidFontPdf(widths))).page(0)).spans;

describe('CID font widths', () => {
	it('reads a range of widths and a list of widths', async () => {
		const spans = await read('1 2 500 ');
		expect(spans.length).toBeGreaterThan(0);
		expect((await read('1 [300 400]')).length).toBeGreaterThan(0);
	});

	it('finishes a /W array of thousands of full ranges', async () => {
		// 4,000 ranges of 65,536 CIDs: 262 million widths if every one were assigned.
		const spans = await read('1 65536 500 '.repeat(4_000));
		expect(spans.length).toBeGreaterThan(0);
	});
});
