import { describe, expect, it } from 'vitest';
import { PdfDocument } from './document';
import { PdfFont } from './fonts';
import { openPdf } from './index';
import { isDict } from './objects';
import {
	distinctCMapRanges,
	distinctWidthRanges,
	paddedFormPdf,
	sharedContentPdf,
	sharedFontPagesPdf,
	sharedFontsPdf,
} from './test-support/shared-load-pdf';

const W = distinctWidthRanges(8);
const C = distinctCMapRanges(12);

/** The expansion budget a document spends loading every font its first page names. */
async function spentLoading(bytes: Uint8Array): Promise<number> {
	const document = await PdfDocument.open(bytes);
	const before = document.work.expansion.left;
	const resources = document.pages[0]!.resources;
	const fonts = await document.dict(resources.get('Font'));
	for (const ref of fonts?.values() ?? []) {
		const dict = await document.dict(ref);
		if (dict && isDict(dict)) await PdfFont.load(document, dict);
	}
	return before - document.work.expansion.left;
}

describe('work shared by the fonts and pages of one document', () => {
	it('loads a /W array and a ToUnicode stream that many fonts share once', async () => {
		const one = await spentLoading(sharedFontsPdf(1, W, C));
		expect(one).toBeGreaterThan(0);
		expect(await spentLoading(sharedFontsPdf(10, W, C))).toBe(one);
	});

	it('loads a font that many pages share once', async () => {
		const bytes = sharedFontPagesPdf(5, W, C);
		const document = await PdfDocument.open(bytes);
		const pdf = await openPdf(bytes);
		const start = document.work.expansion.left;
		for (let page = 0; page < 5; page++) await pdf.page(page);
		const dict = await document.dict(
			(await document.dict(document.pages[0]!.resources.get('Font')))?.get('F1'),
		);
		expect(dict).toBeDefined();
		await PdfFont.load(document, dict!);
		const once = start - document.work.expansion.left;
		const again = await PdfFont.load(document, dict!);
		expect(await PdfFont.load(document, dict!)).toBe(again);
		expect(start - document.work.expansion.left).toBe(once);
	});

	it('gives a document that shares one expensive stream across pages a document-wide token budget', async () => {
		// Each page reads 200,000 tokens; the file is a few kilobytes, so the document may read
		// about two million tokens in all and the later pages say so.
		const pdf = await openPdf(sharedContentPdf(14, 'q Q ', 100_000));
		const first = await pdf.page(0);
		expect(first.notes ?? []).not.toContain(TOO_LARGE);
		for (let page = 1; page < 13; page++) await pdf.page(page);
		const last = await pdf.page(13);
		expect(last.notes).toContain(TOO_LARGE);
	});

	it('stops a page that draws forms padded with whitespace at a byte budget', async () => {
		// 70 draws of a 2 MiB form is 140 MiB of content, past the 128 MiB a page may scan.
		const page = await (await openPdf(paddedFormPdf(70, 2 * 1024 * 1024))).page(0);
		expect(page.notes).toContain('The page content is too long; the rest was not read.');
		expect(page.rules.length).toBeGreaterThan(0);
		expect(page.rules.length).toBeLessThan(70);
	});

	it('reads a modest padded form drawn a few times in full', async () => {
		const page = await (await openPdf(paddedFormPdf(5, 1024 * 1024))).page(0);
		expect(page.rules).toHaveLength(5);
	});
});

const TOO_LARGE = 'The document is too large to read in full; the rest was not read.';
