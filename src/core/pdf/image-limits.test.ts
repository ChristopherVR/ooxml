import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { PAGE_IMAGE_WORK } from './images';
import { flateJpegBombsPdf, sharedImagePagesPdf } from './test-support/shared-image-pdf';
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
