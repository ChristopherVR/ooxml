import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { PAGE_IMAGE_WORK } from './images';
import {
	distinctFlateImagePagesPdf,
	flateJpegBombsPdf,
	logoAfterCrowdedPagePdf,
	corruptImagePagesPdf,
	sharedAbbreviatedJpegPagesPdf,
	sharedFlateJpegPagesPdf,
	sharedImagePagesPdf,
	sharedLetterheadPdf,
} from './test-support/shared-image-pdf';
import { distinctImagesPdf, repeatedImagePdf } from './test-support/hostile-pdf';

describe('picture work limits', () => {
	it('decodes an image drawn many times once', async () => {
		const once = (await (await openPdf(repeatedImagePdf(1, 200))).page(0)).images;
		const many = (await (await openPdf(repeatedImagePdf(60, 200))).page(0)).images;
		expect(once).toHaveLength(1);
		expect(many).toHaveLength(60);
		expect(many.every((image) => image.format === 'png')).toBe(true);
		// The decoded data is shared, not decoded again.
		expect(new Set(many.map((image) => (image as { data: unknown }).data)).size).toBe(1);
	});

	it('refuses the pictures a page asks for past its budget, and says so', async () => {
		// Each 2000 x 2000 image costs 16 MB of work; the page budget allows 18 of them.
		const side = 2000;
		const draws = Math.ceil(PAGE_IMAGE_WORK / (side * side * 4)) + 3;
		const page = await (await openPdf(distinctImagesPdf(draws, side))).page(0);
		const kinds = page.images.map((image) => image.format);
		expect(kinds.filter((kind) => kind === 'png').length).toBeGreaterThan(5);
		expect(kinds.at(-1)).toBe('unsupported');
	});

	it('reads an ordinary page of a few large images in full', async () => {
		const page = await (await openPdf(distinctImagesPdf(4, 2500))).page(0);
		expect(page.images.map((image) => image.format)).toEqual(['png', 'png', 'png', 'png']);
	});
});

describe('picture bytes a document keeps', () => {
	it('refuses Flate wrapped JPEG data past the document budget', async () => {
		const page = await (await openPdf(flateJpegBombsPdf(10, 60 * 1024 * 1024))).page(0);
		const kinds = page.images.map((image) => image.format);
		expect(kinds.filter((kind) => kind === 'jpeg').length).toBeLessThan(10);
		expect(kinds.at(-1)).toBe('unsupported');
		const kept = page.images.reduce((sum, image) => sum + (image.data?.length ?? 0), 0);
		expect(kept).toBeLessThan(400 * 1024 * 1024);
	});

	it('decodes an image shared by the pages of a document once', async () => {
		const pdf = await openPdf(sharedImagePagesPdf(5, 300));
		const first = (await pdf.page(0)).images[0]!;
		const last = (await pdf.page(4)).images[0]!;
		expect(last.format).toBe('png');
		expect(last.data).toBe(first.data);
	});
});

describe('picture reuse and refusals', () => {
	const MIB = 1024 * 1024;

	it('shares the bytes of a kept JPEG bomb drawn many times', async () => {
		const pdf = await openPdf(sharedFlateJpegPagesPdf(1, 60 * MIB, 40));
		const images = (await pdf.page(0)).images;
		expect(images).toHaveLength(40);
		expect(new Set(images.map((image) => image.data)).size).toBe(1);
	});

	it('shares one copy of a bomb used by many pages', async () => {
		const pdf = await openPdf(sharedFlateJpegPagesPdf(30, 60 * MIB));
		const copies = new Set<unknown>();
		for (let page = 0; page < 30; page++)
			for (const image of (await pdf.page(page)).images) copies.add(image.data);
		expect(copies.size).toBe(1);
	});

	it('keeps a letterhead drawn on every page of a long document', async () => {
		// 3 MB drawn on 500 pages is 1.5 GB if every draw were charged; it is 3 MB once.
		const pdf = await openPdf(sharedLetterheadPdf(500, 3 * MIB));
		let missing = 0;
		for (let page = 0; page < 500; page++)
			if ((await pdf.page(page)).images[0]?.format !== 'jpeg') missing++;
		expect(missing).toBe(0);
	});

	it('still reads the text of every page when a shared image is corrupt', async () => {
		for (const inline of [false, true]) {
			const pdf = await openPdf(corruptImagePagesPdf(14, inline));
			for (let page = 0; page < 14; page++)
				expect(
					(await pdf.page(page)).spans.length,
					`page ${page} inline=${inline}`,
				).toBeGreaterThan(0);
		}
	});

	it('does not inflate a JPEG with an abbreviated filter once the allowance is spent', async () => {
		const pdf = await openPdf(sharedAbbreviatedJpegPagesPdf(12, 60 * MIB));
		const read = async (from: number, to: number) => {
			const started = performance.now();
			for (let page = from; page < to; page++) await pdf.page(page);
			return performance.now() - started;
		};
		// The first pages inflate the picture and spend the allowance; the rest must not. Compared
		// with each other, so that a slow runner slows both.
		const inflating = await read(0, 6);
		expect(await read(6, 12)).toBeLessThan(inflating / 2);
	});

	it('does not inflate a JPEG again once the document allowance is spent', async () => {
		const pdf = await openPdf(flateJpegBombsPdf(40, 60 * MIB));
		const images = (await pdf.page(0)).images;
		expect(images.filter((image) => image.format === 'unsupported').length).toBeGreaterThan(30);
	});

	it('decodes a logo on a later page after an earlier page used up its own budget', async () => {
		const pdf = await openPdf(logoAfterCrowdedPagePdf(3, 6000));
		const first = (await pdf.page(0)).images.map((image) => image.format);
		expect(first).toContain('unsupported');
		expect((await pdf.page(1)).images.map((image) => image.format)).toEqual(['png']);
	});

	it('stops decoding distinct Flate pictures past the document budget', async () => {
		// Each 5400 x 5400 gray image costs about 116 million units; the document pays 5e8 and up.
		const pdf = await openPdf(distinctFlateImagePagesPdf(12, 5400));
		let png = 0;
		let refused = 0;
		for (let page = 0; page < 12; page++)
			for (const image of (await pdf.page(page)).images) {
				if (image.format === 'png') png++;
				else refused++;
			}
		expect(png).toBeGreaterThan(0);
		expect(refused).toBeGreaterThan(0);
		// It decodes four or five 5400 x 5400 pictures before the budget refuses the rest: about
		// 6 s alone, past the default 30 s on a loaded CI worker.
	}, 120_000);
});
