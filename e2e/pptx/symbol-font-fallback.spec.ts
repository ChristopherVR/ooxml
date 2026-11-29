/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test } from '@playwright/test';

import { loadDeck, slideElements } from './support/deck';
import { writeSymbolBulletDeck } from './support/symbol-bullet-deck';

test('symbol bullets have an offline last-resort font', async ({ page }, testInfo) => {
	// Simulate a device without Wingdings even on Windows. Keep real font loading
	// and rasterisation for the bundled fallback; only the installed-font probe changes.
	await page.addInitScript(() => {
		const measure = CanvasRenderingContext2D.prototype.measureText;
		CanvasRenderingContext2D.prototype.measureText = function (text) {
			const font = this.font;
			this.font = font.replace(/Wingdings/giu, 'Missing Symbol Face');
			try {
				return measure.call(this, text);
			} finally {
				this.font = font;
			}
		};
	});
	await page.route('**/fonts.googleapis.com/**', (route) => route.abort());
	await page.route('**/fonts.gstatic.com/**', (route) => route.abort());
	const path = await writeSymbolBulletDeck(testInfo.outputPath('symbols.pptx'));
	await loadDeck(page, path);
	const content = slideElements(page).filter({ hasText: 'Symbol 1' }).first();
	await expect(content).toContainText('▪');
	for (const marker of ['❑', '❖', '➢', '✔']) await expect(content).toContainText(marker);
	await expect(content).not.toContainText('§');
	const report = await page.evaluate(async () => {
		const faces = await document.fonts.load('32px "OOXML Noto Symbols"', '▪❑❖➢✔');
		return {
			loaded: faces.length > 0 && faces.every((face) => face.status === 'loaded'),
			inline: document
				.getElementById('ooxml-symbol-fallback')
				?.textContent?.includes('data:font/woff2;base64,'),
		};
	});
	expect(report).toEqual({ loaded: true, inline: true });
	await content.screenshot({ path: testInfo.outputPath('symbols.png') });
});
