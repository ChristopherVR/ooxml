import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { DocxPageLimitError, exportDocxPdf } from './index';

const model = (pages: number): DocumentModel => ({
	blocks: Array.from({ length: pages }, (_, index) => ({
		type: 'paragraph',
		id: `p${index}`,
		runs: [{ text: `Page ${index}` }],
		...(index && { pageBreakBefore: true }),
	})),
	page: {
		width: 800,
		height: 1000,
		marginTop: 90,
		marginRight: 90,
		marginBottom: 90,
		marginLeft: 90,
	},
	warnings: [],
});

describe('maxPages', () => {
	it('stops the layout at the page past the limit', async () => {
		await expect(exportDocxPdf(model(3), { maxPages: 3 })).resolves.toBeDefined();
		await expect(exportDocxPdf(model(4), { maxPages: 3 })).rejects.toThrow(DocxPageLimitError);
		await expect(exportDocxPdf(model(4), { maxPages: 3 })).rejects.toMatchObject({
			code: 'page-limit',
			maxPages: 3,
		});
		await expect(exportDocxPdf(model(4), { maxPages: Infinity })).resolves.toBeDefined();
	});

	it('must be a positive integer', async () => {
		for (const maxPages of [0, -1, 1.5, NaN])
			await expect(exportDocxPdf(model(1), { maxPages })).rejects.toThrow(RangeError);
	});
});

describe('onPage', () => {
	it('hears of each page before it is laid out and written, and can stop the export', async () => {
		const heard: number[] = [];
		await exportDocxPdf(model(3), { onPage: (pages) => heard.push(pages) });
		expect(heard.slice(0, 3)).toEqual([1, 2, 3]);
		// Its header and footer, and the page itself.
		expect(heard.slice(-6)).toEqual([3, 3, 3, 3, 3, 3]);

		const stop = new Error('stop');
		let last = 0;
		await expect(
			exportDocxPdf(model(10), {
				onPage(pages) {
					last = pages;
					if (pages === 4) throw stop;
				},
			}),
		).rejects.toBe(stop);
		expect(last).toBe(4);
	});
});
