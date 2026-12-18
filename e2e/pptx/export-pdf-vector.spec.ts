/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * File > Export > Create PDF writes vector pages by default, like PowerPoint's Save as PDF:
 * one page per visible slide at the slide's own size, text as real PDF text operators (so it is
 * selectable and searchable), hidden slides left out unless Options > Advanced > Save as PDF >
 * "Include hidden slides" is on, and the picture export still available as the compatibility
 * option. The file's streams are inflated and read here, so a binding that silently fell back
 * to one picture per page fails.
 *
 * Run: bunx playwright test export-pdf-vector
 */
import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { crc32, deflateSync, inflateSync } from 'node:zlib';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { PptxHandler } from 'pptx-viewer-core';

import { fixture, loadDeck, loadDeckAt } from './support/deck';
import {
	confirmPdfOptions,
	downloadBytes,
	downloadViaCard,
	EXPORT_DECK,
	exportCard,
	isPdf,
	openBackstageExport,
	PDF_CARD,
	pdfImageXObjectCount,
	pdfOptionsAsked,
	pdfOptionsDialog,
	pdfPageCount,
	seedAdvancedOptions,
	type PdfOptionsChoice,
} from './support/exports';
import { byBinding } from './support/menu-report';
import { acrossFrameworks } from './support/parity';

const VIEWPORT = { width: 1600, height: 950 };
test.use({ viewport: VIEWPORT });
test.describe.configure({ timeout: 240_000 });

/**
 * The small export deck with its second slide hidden (`show="0"`), written once per worker. A
 * small deck keeps these tests about the selection, not about export speed on a heavy deck.
 */
let hiddenDeckPath: Promise<string> | undefined;
function hiddenDeck(): Promise<string> {
	hiddenDeckPath ??= (async () => {
		const zip = await JSZip.loadAsync(await readFile(EXPORT_DECK));
		const part = zip.file('ppt/slides/slide2.xml');
		const xml = await part?.async('string');
		if (!xml?.includes('<p:sld ')) throw new Error('the export deck has no second slide');
		zip.file('ppt/slides/slide2.xml', xml.replace('<p:sld ', '<p:sld show="0" '));
		// A private directory, not a guessable name in the shared temp folder.
		const path = join(await mkdtemp(join(tmpdir(), 'pdf-hidden-slide-')), 'hidden-slide.pptx');
		await writeFile(path, await zip.generateAsync({ type: 'uint8array' }));
		return path;
	})();
	return hiddenDeckPath;
}
/** A deck with picture effects, so the export approximates something. */
const NOTICE_DECK = fixture('image-alpha-effects.pptx');

interface DeckFacts {
	slides: number;
	visible: number;
	/** Page size in points from the slide size. */
	width: number;
	height: number;
}

async function deckFacts(path: string): Promise<DeckFacts> {
	const data = await new PptxHandler().load(new Uint8Array(await readFile(path)).buffer);
	return {
		slides: data.slides.length,
		visible: data.slides.filter((slide) => !slide.hidden).length,
		width: (data.width * 72) / 96,
		height: (data.height * 72) / 96,
	};
}

/** Every content and font stream of the file, inflated. */
function pdfStreams(bytes: Uint8Array): string[] {
	const text = Buffer.from(bytes).toString('latin1');
	const out: string[] = [];
	for (const match of text.matchAll(/<<([^]*?)>>\nstream\n/gu)) {
		const length = Number(/\/Length (\d+)/u.exec(match[1]!)?.[1]);
		const start = match.index! + match[0].length;
		const data = Buffer.from(bytes.subarray(start, start + length));
		if (!/\/FlateDecode/u.test(match[1]!) || /\/Subtype \/Image/u.test(match[1]!)) continue;
		try {
			out.push(inflateSync(data).toString('latin1'));
		} catch {
			// A stream this reader cannot inflate is not a content stream.
		}
	}
	return out;
}

interface PdfFacts {
	isPdf: boolean;
	pages: number;
	images: number;
	textRuns: number;
	mediaBox: string | undefined;
	hasBookmarks: boolean;
	text: string;
}

function readPdf(bytes: Uint8Array): PdfFacts {
	const content = pdfStreams(bytes).join('\n');
	const literal = [...content.matchAll(/\((.*?)\) Tj/gu)].map((m) => m[1]).join(' ');
	return {
		isPdf: isPdf(bytes),
		pages: pdfPageCount(bytes),
		images: pdfImageXObjectCount(bytes),
		textRuns: (content.match(/\bT[jJ]\b/gu) ?? []).length,
		mediaBox: /\/MediaBox \[([^\]]*)\]/u.exec(Buffer.from(bytes).toString('latin1'))?.[1],
		hasBookmarks: /\/Outlines\b/u.test(Buffer.from(bytes).toString('latin1')),
		text: literal,
	};
}

async function exportPdf(
	page: Page,
	choice: PdfOptionsChoice = {},
): Promise<PdfFacts & { asked: boolean }> {
	await openBackstageExport(page);
	const download = await downloadViaCard(page, PDF_CARD, 180_000, choice);
	expect(download.suggestedFilename()).toMatch(/\.pdf$/u);
	return { ...readPdf(await downloadBytes(download)), asked: pdfOptionsAsked.get(page) === true };
}

/** A noisy PNG of `width` by `height`: a photo-like picture that does not compress to nothing. */
function noisyPng(width: number, height: number): string {
	const row = width * 3 + 1;
	const raw = Buffer.alloc(row * height);
	let seed = 11;
	for (let y = 0; y < height; y += 1) {
		for (let x = 0; x < width * 3; x += 1) {
			seed = (seed * 1103515245 + 12345) & 0x7fffffff;
			raw[y * row + 1 + x] = ((x / 3 + y) / 6 + (seed % 48)) & 0xff;
		}
	}
	const chunk = (type: string, body: Buffer): Buffer => {
		const head = Buffer.alloc(4);
		head.writeUInt32BE(body.length);
		const crc = Buffer.alloc(4);
		crc.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type), body])));
		return Buffer.concat([head, Buffer.from(type), body, crc]);
	};
	const header = Buffer.alloc(13);
	header.writeUInt32BE(width, 0);
	header.writeUInt32BE(height, 4);
	header.set([8, 2, 0, 0, 0], 8);
	const png = Buffer.concat([
		Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
		chunk('IHDR', header),
		chunk('IDAT', deflateSync(raw)),
		chunk('IEND', Buffer.alloc(0)),
	]);
	return `data:image/png;base64,${png.toString('base64')}`;
}

test.describe('Save as PDF > Optimize for', () => {
	test('Minimum size writes a smaller PDF than Standard for a deck with a large picture', async ({
		page,
	}) => {
		const { handler, createSlide } = await PptxHandler.create();
		const slide = createSlide('Blank')
			.addImage(noisyPng(1400, 1000), { x: 40, y: 40, width: 400, height: 285 })
			.build();
		const path = join(await mkdtemp(join(tmpdir(), 'pdf-optimize-')), 'large-picture.pptx');
		await writeFile(path, new Uint8Array(await handler.save([slide])));
		const sizes: number[] = [];
		for (const minimumSize of [false, true]) {
			await loadDeck(page, path);
			await openBackstageExport(page);
			const download = await downloadViaCard(page, PDF_CARD, 180_000, { minimumSize });
			const bytes = await downloadBytes(download);
			expect(isPdf(bytes)).toBe(true);
			sizes.push(bytes.length);
		}
		const [standard, minimum] = sizes as [number, number];
		expect(minimum).toBeLessThan(standard / 2);
	});
});

test.describe('vector PDF export', () => {
	test('keeps web links and slide jumps on the linked text ranges', async ({ page }) => {
		const { handler, createSlide } = await PptxHandler.create();
		const first = createSlide('Blank').addText(
			[
				{ text: 'Read ' },
				{ text: 'the website', style: { link: { url: 'https://example.com/pdf-range' } } },
				{ text: ' or go to ' },
				{ text: 'the next slide', style: { link: { slideIndex: 1 } } },
			],
			{ x: 40, y: 50, width: 800, height: 100 },
		);
		const next = createSlide('Blank').addText('Destination');
		const path = join(await mkdtemp(join(tmpdir(), 'pdf-text-links-')), 'text-links.pptx');
		await writeFile(path, new Uint8Array(await handler.save([first.build(), next.build()])));
		await loadDeck(page, path);
		await openBackstageExport(page);
		const download = await downloadViaCard(page, PDF_CARD, 180_000);
		const pdf = Buffer.from(await downloadBytes(download)).toString('latin1');
		const links = pdf.match(/\/Subtype \/Link[^\r\n]+/gu) ?? [];
		expect(links).toHaveLength(2);
		expect(links[0]).toContain('/S /URI /URI (https://example.com/pdf-range)');
		expect(links[1]).toMatch(/\/Dest \[\d+ 0 R \/XYZ 0 [\d.]+ null\]/u);
		const rectangles = links.map((link) =>
			/\/Rect \[([^\]]+)\]/u.exec(link)?.[1]?.split(' ').map(Number),
		);
		expect(rectangles[0]?.[0]).toBeLessThan(rectangles[0]?.[2] ?? 0);
		expect(rectangles[0]?.[2]).toBeLessThan(rectangles[1]?.[0] ?? 0);
	});

	test('writes slide-sized pages with real text, one per slide', async ({ page }) => {
		const facts = await deckFacts(EXPORT_DECK);
		await loadDeck(page, EXPORT_DECK);
		const pdf = await exportPdf(page);
		expect(pdf.isPdf).toBe(true);
		expect(pdf.hasBookmarks).toBe(true);
		expect(pdf.pages).toBe(facts.visible);
		expect(pdf.mediaBox).toBe(`0 0 ${facts.width} ${facts.height}`);
		expect(pdf.textRuns, 'slide text must be PDF text operators').toBeGreaterThan(facts.visible);
		expect(pdf.images, 'pages must not be one picture each').toBeLessThan(facts.visible);
	});

	test('leaves hidden slides out unless the option includes them', async ({ page }) => {
		const deck = await hiddenDeck();
		const facts = await deckFacts(deck);
		expect(facts.visible).toBeLessThan(facts.slides);
		await loadDeck(page, deck);
		expect((await exportPdf(page)).pages).toBe(facts.visible);
	});

	test('includes hidden slides when Options > Advanced asks for them', async ({ page }) => {
		const deck = await hiddenDeck();
		const facts = await deckFacts(deck);
		await seedAdvancedOptions(page, { pdfIncludeHiddenSlides: true });
		await loadDeck(page, deck);
		expect((await exportPdf(page)).pages).toBe(facts.slides);
	});

	test('the options step exports the current slide or a range', async ({ page }) => {
		const deck = await hiddenDeck();
		const facts = await deckFacts(deck);
		await loadDeck(page, deck);
		expect((await exportPdf(page, { range: 'current' })).pages).toBe(1);
		// Slides 1-3 counted with hidden slides in the numbering, all included.
		expect(
			(await exportPdf(page, { range: 'slides', from: 1, to: 3, includeHidden: true })).pages,
		).toBe(Math.min(3, facts.slides));
	});

	test('the options step can be cancelled without a download', async ({ page }) => {
		await loadDeck(page, EXPORT_DECK);
		await openBackstageExport(page);
		const downloads: string[] = [];
		page.on('download', (download) => downloads.push(download.suggestedFilename()));
		await page
			.locator('[role="dialog"][aria-label="File"]')
			.getByRole('button', { name: PDF_CARD })
			.first()
			.click();
		await expect(pdfOptionsDialog(page)).toBeVisible();
		await page.keyboard.press('Escape');
		await expect(page.locator('pptx-ui-pdf-export-dialog')).toHaveCount(0);
		await page.waitForTimeout(1_000);
		expect(downloads).toEqual([]);
	});

	test(
		'every binding shows one notice exactly when the PDF approximated something',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					let approximated = false;
					page.on('console', (message) => {
						if (message.text().startsWith('[pptx-viewer] PDF export:')) approximated = true;
					});
					await loadDeckAt(page, origin, NOTICE_DECK);
					await exportPdf(page);
					// The report is logged after the file is saved, so the download can arrive first.
					for (let waited = 0; !approximated && waited < 10_000; waited += 100) {
						await page.waitForTimeout(100);
					}
					const notice = page.locator(
						'[data-testid="pptx-compat-toast"][data-code="PDF_EXPORT_APPROXIMATED"]',
					);
					if (approximated)
						await notice
							.first()
							.waitFor({ timeout: 10_000 })
							.catch(() => {});
					return {
						approximated,
						notices: await notice.count(),
						details: await notice.locator('details li').count(),
						message:
							(await notice
								.first()
								.locator('.message')
								.textContent()
								.catch(() => '')) ?? '',
					};
				},
				{ viewport: VIEWPORT },
			);
			const problems = byBinding(results).flatMap(({ name, value }) => {
				// The deck's picture effects must be approximated, or this test proves nothing.
				if (!value.approximated) return [`${name}: the export reported no approximations`];
				const issues: string[] = [];
				if (value.notices !== 1) issues.push(`${name}: ${value.notices} PDF notices, expected 1`);
				if (!/^PDF saved with approximations: .+\.$/u.test(value.message))
					issues.push(`${name}: notice text "${value.message}"`);
				if (value.details < 1) issues.push(`${name}: the notice lists no details`);
				return issues;
			});
			expect(problems.join('\n')).toBe('');
		},
	);

	test('reports a failed PDF download and clears the warning after a successful retry', async ({
		page,
	}) => {
		await loadDeck(page, EXPORT_DECK);
		await page.evaluate(() => {
			const create = URL.createObjectURL.bind(URL);
			URL.createObjectURL = (blob) => {
				if (blob instanceof Blob && blob.type === 'application/pdf') {
					URL.createObjectURL = create;
					throw new DOMException('Temporary PDF download failure', 'NotReadableError');
				}
				return create(blob);
			};
		});
		const failed = page.locator('[data-testid="pptx-compat-toast"][data-code="PDF_EXPORT_FAILED"]');
		const downloads: string[] = [];
		page.on('download', (download) => downloads.push(download.suggestedFilename()));

		await openBackstageExport(page);
		await exportCard(page, PDF_CARD).click();
		expect(await confirmPdfOptions(page, { cancel: true })).toBe(true);
		await expect(pdfOptionsDialog(page)).toHaveCount(0);
		await expect(failed).toHaveCount(0);
		expect(downloads).toEqual([]);

		await openBackstageExport(page);
		await exportCard(page, PDF_CARD).click();
		expect(await confirmPdfOptions(page, { range: 'current' })).toBe(true);
		await expect(failed).toContainText('The PDF could not be saved. Try exporting it again.', {
			timeout: 120_000,
		});
		expect(downloads).toEqual([]);

		const retry = await exportPdf(page, { range: 'current' });
		expect(retry.isPdf).toBe(true);
		expect(retry.pages).toBe(1);
		await expect(failed).toHaveCount(0);
		expect(downloads).toHaveLength(1);
	});

	test('keeps the picture export as the compatibility option', async ({ page }) => {
		const facts = await deckFacts(EXPORT_DECK);
		await seedAdvancedOptions(page, { pdfSlidesAsPictures: true });
		await loadDeck(page, EXPORT_DECK);
		const pdf = await exportPdf(page);
		expect(pdf.pages).toBe(facts.slides);
		expect(pdf.images).toBeGreaterThanOrEqual(facts.slides);
	});

	test(
		'every binding reads Options > Advanced > Save as PDF',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const facts = await deckFacts(EXPORT_DECK);
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					await seedAdvancedOptions(page, { pdfSlidesAsPictures: true });
					await loadDeckAt(page, origin, EXPORT_DECK);
					return exportPdf(page);
				},
				{ viewport: VIEWPORT },
			);
			const problems = byBinding(results).flatMap(({ name, value }) =>
				value.pages === facts.slides && value.images >= facts.slides
					? []
					: [
							`${name}: "Save slides as pictures" gave ${value.pages} pages, ${value.images} images`,
						],
			);
			expect(problems.join('\n')).toBe('');
		},
	);

	test(
		'every binding asks for the range and exports only those slides',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const facts = await deckFacts(EXPORT_DECK);
			expect(facts.visible).toBe(facts.slides);
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					await loadDeckAt(page, origin, EXPORT_DECK);
					return exportPdf(page, { range: 'slides', from: 2, to: 3 });
				},
				{ viewport: VIEWPORT },
			);
			const problems = byBinding(results).flatMap(({ name, value }) => [
				...(value.asked ? [] : [`${name}: Export > PDF showed no options step`]),
				...(value.pages === 2 ? [] : [`${name}: slides 2-3 gave ${value.pages} pages`]),
			]);
			expect(problems.join('\n')).toBe('');
		},
	);

	test(
		'every binding writes vector pages with text',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const facts = await deckFacts(EXPORT_DECK);
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					await loadDeckAt(page, origin, EXPORT_DECK);
					return exportPdf(page);
				},
				{ viewport: VIEWPORT },
			);
			const problems = byBinding(results).flatMap(({ name, value }) => {
				const issues: string[] = [];
				if (value.pages !== facts.visible)
					issues.push(`${name}: ${value.pages} pages, expected ${facts.visible}`);
				if (value.textRuns <= facts.visible) issues.push(`${name}: no PDF text operators`);
				if (value.images >= facts.visible) issues.push(`${name}: pages are pictures`);
				return issues;
			});
			expect(problems.join('\n')).toBe('');
		},
	);
});
