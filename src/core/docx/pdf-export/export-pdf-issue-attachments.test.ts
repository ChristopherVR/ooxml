import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { openPdf, type PdfPageContent } from '../../pdf';
import { loadDocx } from '../index';
import { at } from '../layout/test-helpers';
import { exportDocxPdf, type DocxPdfOptions } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { createFontFileMeasurer } from './font-measurer';

const fonts = referenceFonts();
const fontMeasurer = createFontFileMeasurer(fonts);

async function exportFixture(issue: number, name: string, options: DocxPdfOptions = {}) {
	const source = await readFile(
		new URL(`./__fixtures__/issue-reports/${issue}/${name}.docx`, import.meta.url),
	);
	const { model, media } = await loadDocx(source);
	const { bytes } = await exportDocxPdf(model, { fonts, ...(media && { media }), ...options });
	const pdf = await openPdf(bytes);
	return Promise.all(
		Array.from({ length: pdf.pageCount }, (_, index) => pdf.page(index, { images: true })),
	);
}

async function exportFirstPage(issue: number, name: string, options?: DocxPdfOptions) {
	return at(await exportFixture(issue, name, options), 0);
}

function spans(page: PdfPageContent, text: string) {
	return page.spans.filter((span) => span.text.trim() === text);
}

function near(actual: number | undefined, expected: number) {
	expect(actual ?? NaN).toBeCloseTo(expected, 0);
}

function coordinates(actual: readonly number[], expected: readonly number[]) {
	expect(actual).toHaveLength(expected.length);
	for (const [index, point] of expected.entries()) near(actual[index], point);
}

describe('paragraph and list layout from the original issue attachments', () => {
	it.each([
		['aligned-line-split-by-square-picture', [355.9, 384.9, 326.9], 3],
		['footer-picture-square-centered', [355.9], 1],
	] as const)('aligns text on both sides of the picture in %s (#630)', async (name, x, images) => {
		const page = await exportFirstPage(630, name);
		expect(page.images).toHaveLength(images);
		const right = spans(page, 'adipiscing').filter((span) =>
			page.images.some((image) => Math.abs(image.y + image.height + 4.3 - span.y) < 0.5),
		);
		coordinates(
			right.map((span) => span.x),
			x,
		);
	});

	it.each([
		['nobreakhyphen-after-space', true],
		['hyphen-minus-control', false],
	] as const)('wraps the first TEMPORA in %s (#631)', async (name, wraps) => {
		const page = await exportFirstPage(631, name, { fonts: [] });
		const ut = at(spans(page, 'UT'), 0);
		const tempora = at(spans(page, 'TEMPORA'), 0);
		const precedingLine = Math.max(
			...page.spans.filter((span) => span.text.trim() && span.y < ut.y - 0.01).map(({ y }) => y),
		);
		expect(tempora.y).toBeCloseTo(wraps ? ut.y : precedingLine, 3);
	});

	it.each([
		['empty-numbered-paragraph-large-label', 14],
		['empty-numbered-paragraph-large-label-control', 10],
	] as const)(
		'keeps the line pitch across empty decimal items in %s (#632)',
		async (name, size) => {
			const page = await exportFirstPage(632, name);
			const baselines = ['A', 'B', 'C'].map((text) => at(spans(page, text), 0).y);
			const [a, b, c] = [at(baselines, 0), at(baselines, 1), at(baselines, 2)];
			// The first group has one empty item between A and B and two between B and C.
			const pitch = (b - a) / 2;
			expect((c - b) / 3).toBeCloseTo(pitch, 1);
			expect(
				page.spans.find((span) => span.y === a && span.text.trim() === '1.')?.fontSize,
			).toBeCloseTo(size, 0);
		},
	);

	it.each([
		['forget-last-tab-alignment-compat11', [266.4, 462.2]],
		['forget-last-tab-alignment-compat15-control', [170.1, 269.4]],
	] as const)('keeps the tab alignment of %s (#634)', async (name, x) => {
		const page = await exportFirstPage(634, name);
		const leadingTwos = spans(page, '2').filter(
			(span) => span.y < 90 || Math.abs(span.y - 330.4) < 0.5,
		);
		coordinates(
			leadingTwos.map((span) => span.x),
			x,
		);
	});

	it('squeezes the space run and keeps xyz on the justified line (#635)', async () => {
		const pages = await exportFixture(635, 'justified-run-of-spaces');
		expect(pages).toHaveLength(2);
		const second = at(pages, 1);
		const matches = spans(second, 'xyz');
		const kept = matches.filter((span) => span.x > 500);
		expect(kept).toHaveLength(7);
		coordinates(
			matches.slice(-3).map((span) => span.x),
			[70.94, 70.94, 70.94],
		);
	});

	it('keeps the single-space control on the same line when it fits (#635)', async () => {
		const pages = await exportFixture(635, 'justified-single-spaces-control');
		expect(pages).toHaveLength(2);
		near(spans(at(pages, 1), 'nnnnnnnnnnnnn')[0]?.y, 192.5);
	});

	it.each([
		['list-tab-stop-further-control', [99.86, 99.86, 100.34, 106.82]],
		['list-tab-stop-just-after-label', [99.14, 99.14, 99.38, 99.38, 99.5, 99.62, 99.74]],
	] as const)('uses the explicit list tabs in %s (#638)', async (name, x) => {
		const page = await exportFirstPage(638, name, {
			measurer: {
				...fontMeasurer,
				// The three marks are about 0.46 em wide in the source fonts.
				widthOf: (text, font) =>
					/^[–•▪\uf0b7\uf0a7]$/.test(text) ? 0.46 * font.sizePx : fontMeasurer.widthOf(text, font),
			},
		});
		expect(spans(page, 'Lorem')).toHaveLength(x.length);
		for (const [index, span] of spans(page, 'Lorem').entries()) {
			expect(Math.abs(span.x - at(x, index))).toBeLessThan(0.12);
		}
	});

	it.each(['numbering-label-bold-off', 'numbering-label-bold-off-control'])(
		'keeps the label style separate from the text in %s (#639)',
		async (name) => {
			const page = await exportFirstPage(639, name, { fonts: [] });
			const label = at(spans(page, 'a)'), 0);
			const items = spans(page, 'Line');
			expect(label.font).toMatchObject({ bold: false, italic: false });
			expect(items.map(({ font }) => [font.bold, font.italic])).toEqual([
				[true, false],
				[true, false],
				[false, true],
				[false, true],
				[false, false],
				[false, false],
			]);
		},
	);

	it.each([
		['symbol-bullet-arial', 561.7],
		['symbol-bullet-times', 563.3],
		['symbol-bullet-calibri-control', 582.1],
	] as const)('uses the symbol ascent and body descent in %s (#645)', async (name, baseline) => {
		const page = await exportFirstPage(645, name, {
			measurer: {
				...fontMeasurer,
				ascentOf: (font) =>
					font.family === 'Symbol' ? 1.01 * font.sizePx : fontMeasurer.ascentOf!(font),
			},
		});
		expect(spans(page, 'Bullet')).toHaveLength(30);
		expect(Math.abs(spans(page, 'Line').at(-1)!.y - baseline)).toBeLessThan(3);
	});

	it.each([
		['spaces-only-line', false],
		['tabs-only-line', false],
		['tabs-with-text-control', true],
	] as const)('uses the 8 pt paragraph mark for %s (#648)', async (name, text) => {
		const page = await exportFirstPage(648, name);
		coordinates(
			spans(page, 'Line').map((span) => span.y),
			[82, 105],
		);
		expect(spans(page, 'small')).toHaveLength(text ? 1 : 0);
	});
});

describe('page geometry from the original issue attachments', () => {
	it.each([
		['floating-table-negative-offset-taller-than-space-left', 3, 1, 80.06],
		['floating-table-offset-minus-200-at-page-bottom', 2, 1, 71.76],
		['floating-table-offset-minus-34-at-page-bottom', 2, 1, 80.06],
		['floating-table-offset-minus-400-at-page-bottom', 2, 1, 61.8],
		['floating-table-offset-zero-at-page-bottom-control', 2, 0, 686.14],
	] as const)(
		'starts the floating table on its Word page in %s (#633)',
		async (name, count, start, y) => {
			const pages = await exportFixture(633, name);
			expect(pages).toHaveLength(count);
			expect(pages.findIndex((page) => spans(page, 'R1A').length > 0)).toBe(start);
			near(spans(at(pages, start), 'R1A')[0]?.y, y);
		},
	);

	it.each([
		[636, 'keepnext-widow-keeplines', 2, 1, 'K43', 81.98],
		[636, 'keepnext-widow-multiline', 2, 0, 'K43', 661.66],
		[636, 'keepnext-widow-off-control', 2, 0, 'P48', 730.68],
		[636, 'keepnext-widow-one-line', 2, 1, 'P48', 81.98],
		[637, 'keepnext-compat14-chain', 3, 1, 'C37', 81.98],
		[637, 'keepnext-compat14-moved-whole', 3, 1, 'K39', 81.98],
		[637, 'keepnext-compat15-control', 2, 0, 'K39', 606.46],
	] as const)('matches Word page breaks for #%d %s', async (issue, name, count, index, text, y) => {
		const pages = await exportFixture(issue, name);
		expect(pages).toHaveLength(count);
		expect(pages.findIndex((page) => spans(page, text).length > 0)).toBe(index);
		near(spans(at(pages, index), text)[0]?.y, y);
	});

	it.each(['page-break-in-table-cell', 'page-break-in-table-cell-control'])(
		'keeps the table and following paragraph on page one in %s (#640)',
		async (name) => {
			const pages = await exportFixture(640, name);
			expect(pages).toHaveLength(1);
			const page = at(pages, 0);
			coordinates(
				spans(page, 'Cell').map((span) => span.y),
				[118.8, 118.8, 171.3, 171.3, 238.2, 238.2],
			);
			near(spans(page, 'Line').at(-1)?.y, 253.2);
		},
	);

	it.each([
		['paragraph-bottom-border', [111.98, 99.5, 525.96, 99.98]],
		['paragraph-box-border', [107.54, 84.62, 530.4, 115.22]],
	] as const)('matches the outer border geometry in %s (#641)', async (name, bounds) => {
		const page = await exportFirstPage(641, name);
		const rules = page.rules;
		coordinates(
			[
				Math.min(...rules.map(({ x0 }) => x0)),
				Math.min(...rules.map(({ y0 }) => y0)),
				Math.max(...rules.map(({ x1 }) => x1)),
				Math.max(...rules.map(({ y1 }) => y1)),
			],
			bounds,
		);
	});

	it.each([
		['picture-top-bottom-spacing-before', [165.3, 179.8]],
		['picture-top-bottom-spacing-before-control', [153.3, 167.8]],
	] as const)('applies the anchor spacing after the pictures in %s (#642)', async (name, textY) => {
		const pages = await exportFixture(642, name);
		coordinates(
			pages.flatMap((page) => page.images.map((image) => image.y)),
			[70.8, 85.3],
		);
		coordinates(
			pages.flatMap((page) => spans(page, 'Case').map((span) => span.y)),
			textY,
		);
	});

	it.each(['row-height-border-not-on-all-cells', 'row-height-border-not-on-all-cells-control'])(
		'keeps the Word table height in %s (#644)',
		async (name) => {
			const page = await exportFirstPage(644, name);
			coordinates(
				spans(page, 'After').map((span) => span.y),
				[314.69, 561.1],
			);
		},
	);

	it.each([
		['top-bottom-pictures-three-in-a-row', [70.8, 171.8, 272.8], 355.2],
		['top-bottom-pictures-three-in-a-row-control', [70.8, 171.8], 283.2],
	] as const)('keeps each picture with its own anchor in %s (#646)', async (name, y, lastText) => {
		const page = await exportFirstPage(646, name);
		coordinates(
			page.images.map((image) => image.y),
			y,
		);
		coordinates(
			spans(page, 'Text').map((span) => span.y),
			[153.3, 254.3, lastText],
		);
	});

	it('fits the original flat watermark to its 159.85 pt shape (#647)', async () => {
		const page = await exportFirstPage(647, 'text-watermark-tahoma-flat');
		const [watermark] = spans(page, 'draft');
		expect(watermark?.font.bold).toBe(false);
		near(watermark?.fontSize, 159.85);
		coordinates(
			spans(page, 'Body').map((span) => span.y),
			[82, 95.8],
		);
	});
});
