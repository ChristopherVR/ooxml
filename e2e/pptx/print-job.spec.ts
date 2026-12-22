/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * File > Print in all five bindings: the shared print job plan.
 *
 * Every binding used to decide on its own which slides a confirmed Print prints, how it renders
 * them and what the print window is called, and they drifted: React never took its vector path
 * (it captured every slide of the deck as an image), Vue and vanilla titled the window "Slides
 * (Vector)" in every language. With the defaults (all slides, full-page slides, hidden slides
 * left out) every binding now prints one vector page per visible slide under the "Slides" title.
 *
 * The print window is read as each binding opens it: a popup in four bindings, a hidden iframe
 * (`srcdoc`) in Svelte. `window.print` is stubbed, so nothing reaches a printer dialog.
 *
 * Run: bunx playwright test print-job
 */
import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import { PptxHandler } from 'pptx-viewer-core';

import { fixture, loadDeck, ribbon, SAMPLE_DECK } from './support/deck';
import { SYM_CHECK, writeSvgTextDeck } from './support/svg-text-deck';
import { writeSymbolBulletDeck } from './support/symbol-bullet-deck';

test.use({ viewport: { width: 1440, height: 900 } });

/** How many slides of a deck may print by default: hidden ones are left out, as in PowerPoint. */
async function visibleSlideCount(path: string): Promise<number> {
	const data = await new PptxHandler().load(new Uint8Array(await readFile(path)).buffer);
	return data.slides.filter((slide) => !slide.hidden).length;
}

/** File > Print > Print Presentation: the binding's Print dialog. */
async function openPrintDialog(page: Page) {
	await ribbon(page).getByRole('tab', { name: 'File', exact: true }).click();
	const shell = page.locator('[role="dialog"][aria-label="File"]');
	await shell.waitFor();
	await shell.locator('[data-pptx-backstage-nav-item]', { hasText: 'Print' }).first().click();
	await page
		.getByRole('button', { name: /Print Presentation/u })
		.first()
		.click();
	const dialog = page.locator('[role="dialog"]').filter({ hasText: /print/iu }).last();
	await expect(dialog).toBeVisible();
	return dialog;
}

/** Confirm Print and return the document it writes, from the popup or the hidden iframe. */
async function confirmAndReadPrintDocument(page: Page): Promise<string> {
	const dialog = await openPrintDialog(page);
	// Whichever the binding uses arrives first; the other one times out quietly.
	const popup = page.waitForEvent('popup', { timeout: 30_000 }).catch(() => null);
	const frame = page.locator('iframe[srcdoc]').last();
	const framed = frame
		.waitFor({ state: 'attached', timeout: 30_000 })
		.then(() => 'iframe' as const)
		.catch(() => null);
	await dialog
		.getByRole('button', { name: /^print$/iu })
		.last()
		.click();
	const opened = await Promise.race([popup, framed]);
	if (opened === 'iframe') {
		return (await frame.getAttribute('srcdoc')) ?? '';
	}
	expect(opened, 'Print must open a print window or a print frame').not.toBeNull();
	if (!opened) {
		return '';
	}
	let html = '';
	await expect
		.poll(
			async () => {
				html = await opened.content();
				return /<\/body>/u.test(html) && /class="(?:print-slide-page|page slide-page)"/u.test(html);
			},
			{ message: 'the print window must receive its document', timeout: 30_000 },
		)
		.toBeTruthy();
	return html;
}

/** Print the SVG text deck and read the first page's tspans (text, size, fill, family). */
async function printSvgTextDeck(page: Page, path: string) {
	await page.context().addInitScript(() => {
		window.print = () => {};
	});
	await loadDeck(page, await writeSvgTextDeck(path));
	const html = await confirmAndReadPrintDocument(page);
	const first = html.split(/class="print-slide-page"/u)[1] ?? '';
	const tspans = [...first.matchAll(/<tspan([^>]*)>([^<]*)<\/tspan>/gu)].map(
		([, attributes = '', text = '']) => ({
			text,
			size: Number(/font-size="([^"]*)"/u.exec(attributes)?.[1]),
			fill: /fill="([^"]*)"/u.exec(attributes)?.[1],
			family: /font-family="([^"]*)"/u.exec(attributes)?.[1],
		}),
	);
	return { html: first, tspans };
}

test.describe('print job', () => {
	test('prints every visible slide as one vector page under the Slides title', async ({ page }) => {
		// On the context, so the print popup gets it too: a real print there fires `afterprint`,
		// which closes the window before its document is read.
		await page.context().addInitScript(() => {
			window.print = () => {};
		});
		const expected = await visibleSlideCount(SAMPLE_DECK);
		await loadDeck(page, SAMPLE_DECK);

		const html = await confirmAndReadPrintDocument(page);

		expect(/<title>([^<]*)<\/title>/u.exec(html)?.[1], 'the print window title').toBe('Slides');
		expect(
			html.match(/class="print-slide-page"/gu) ?? [],
			'one vector page per visible slide',
		).toHaveLength(expected);
		expect(html, 'no slide printed as a captured image').not.toMatch(/class="slide-img"/u);
		expect(html, 'a deck without symbol text carries no symbol face').not.toContain(
			'OOXML Noto Symbols',
		);
	});

	test('prints Wingdings bullets as Unicode symbols in the bundled symbol face', async ({
		page,
	}, testInfo) => {
		await page.context().addInitScript(() => {
			window.print = () => {};
		});
		// A device without Wingdings prints the literal characters (`§` for the square) unless the
		// vector pages translate them as the screen does and carry the face that draws them.
		await loadDeck(page, await writeSymbolBulletDeck(testInfo.outputPath('symbols.pptx')));

		const html = await confirmAndReadPrintDocument(page);

		const first = html.split(/class="print-slide-page"/u)[1] ?? '';
		for (const marker of ['▪', '❑', '❖', '➢', '✔']) expect(first).toContain(marker);
		expect(first, 'no Wingdings code printed as text').not.toMatch(/[§ü]/u);
		expect(first, 'the markers name the bundled symbol face').toMatch(
			/font-family="Georgia, (?:&quot;|")OOXML Noto Symbols(?:&quot;|")"/u,
		);
		const rules = [
			...html.matchAll(/@font-face\s*\{[^}]*font-family: "OOXML Noto Symbols";[^}]*\}/gu),
		];
		expect(rules.length, 'one rule for the bundled symbol face').toBe(1);
		expect(rules[0]?.[0]).toContain('src: url("data:font/woff2;base64,');
	});

	test('prints a:sym text in its symbol face', async ({ page }, testInfo) => {
		const { html, tspans } = await printSvgTextDeck(page, testInfo.outputPath('svg-text.pptx'));

		expect(html, 'the Wingdings private-use code is not printed as text').not.toContain(SYM_CHECK);
		const check = tspans.find((tspan) => tspan.text.startsWith('\u2714'));
		expect(check?.family, 'the a:sym character is drawn in the bundled symbol face').toContain(
			'OOXML Noto Symbols',
		);
	});

	test('prints a bullet at its own size, colour and typeface', async ({ page }, testInfo) => {
		const { tspans } = await printSvgTextDeck(page, testInfo.outputPath('svg-text.pptx'));

		const arrow = tspans.find((tspan) => tspan.text.startsWith('\u2192'));
		const text = tspans.find((tspan) => tspan.text.includes('Bulleted'));
		expect(arrow?.fill, 'buClr').toBe('#FF0000');
		// The similar fonts behind it are for a device without Arial.
		expect(arrow?.family, 'buFont').toMatch(/^Arial(?:,|$)/u);
		expect(arrow?.size, 'buSzPct is half the 32 pt text').toBeCloseTo((32 * (96 / 72)) / 2, 1);
		expect(text?.fill, 'the text keeps its own colour').toBe('#0000FF');
	});

	test("carries the deck's embedded fonts into the vector print document", async ({ page }) => {
		await page.context().addInitScript(() => {
			window.print = () => {};
		});
		// Embeds Lato in four files that match their slots (see embedded-fonts.spec.ts); the print
		// document is another document, so the faces must travel with it as @font-face rules.
		await loadDeck(
			page,
			fixture('Slide_Animations_Speaker_comments_8_Slides_2_7_MB_c8f64d1a03.pptx'),
		);

		const html = await confirmAndReadPrintDocument(page);

		const lato = [...html.matchAll(/@font-face\s*\{[^}]*font-family: "Lato";[^}]*\}/gu)];
		expect(lato.length, 'one rule per embedded Lato file').toBe(4);
		for (const [rule] of lato) expect(rule).toMatch(/src: url\("(?:blob|data):/u);
	});
});
