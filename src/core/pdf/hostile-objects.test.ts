import { describe, expect, it } from 'vitest';
import { openForMerge } from './merge';
import { openPdf } from './index';
import { PdfDocument } from './document';
import { kidsAtOneObjectPdf, selfHeldStreamPdf, trailersPdf } from './test-support/hostile-objects';

describe('a PDF that sends its reader to the same place over and over', () => {
	it('reads an object only for its own number, and a missing one once', async () => {
		const reader = await openPdf(kidsAtOneObjectPdf(50, 100_000));
		expect(reader.pageCount).toBe(0);
	}, 5_000);

	it('does not wait for an object stream that lies in itself', async () => {
		for (const filter of [false, true])
			expect((await openPdf(selfHeldStreamPdf(filter))).pageCount).toBe(0);
	});

	it('reads nested trailers once', async () => {
		expect((await openPdf(trailersPdf(50_000))).pageCount).toBe(0);
	}, 5_000);

	it('counts the pages that are missing or listed twice', async () => {
		const text =
			'%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R 3 0 R 9 0 R 4 0 R] >>\nendobj\n3 0 obj\n<< /Type /Page >>\nendobj\n4 0 obj\n<< /Type /Pages /Kids 9 0 R >>\nendobj\ntrailer\n<< /Root 1 0 R >>';
		const document = await PdfDocument.open(new TextEncoder().encode(text));
		expect([document.pages.length, document.missingPages]).toEqual([1, 3]);
	});

	it('stops at a deadline', async () => {
		await expect(openForMerge(trailersPdf(3), { deadline: 0 })).rejects.toThrow('too long');
	});
});
