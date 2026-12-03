import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { manyTinyTextPdf } from './test-support/hostile-pdf';

describe('text span limit', () => {
	it('reads every span of an ordinary page', async () => {
		const page = await (await openPdf(manyTinyTextPdf(2000))).page(0);
		expect(page.spans).toHaveLength(2000);
		expect(page.notes ?? []).toEqual([]);
	});

	it('lists a bounded number of spans for a page of one-letter operators', async () => {
		const page = await (await openPdf(manyTinyTextPdf(520_000))).page(0);
		expect(page.spans).toHaveLength(500_000);
		expect(page.notes).toContain('The page shows too much text; the rest was not read.');
	});
});
