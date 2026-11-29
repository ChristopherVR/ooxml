/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test, type Locator } from '@playwright/test';

import { loadDeck, slideElements } from './support/deck';
import { writeSmallCapsDeck } from './support/small-caps-deck';

/** Each painted piece of text in `host`, with how it is drawn, and the width of the line. */
const drawn = (host: Locator) =>
	host.evaluate((root) => {
		const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
		const pieces: { text: string; size: number; transform: string; variant: string }[] = [];
		let left = Infinity;
		let right = -Infinity;
		for (let node = walker.nextNode(); node; node = walker.nextNode()) {
			const text = node.textContent ?? '';
			if (!text) continue;
			const style = getComputedStyle(node.parentElement!);
			pieces.push({
				text,
				size: Number.parseFloat(style.fontSize),
				transform: style.textTransform,
				variant: style.fontVariantCaps,
			});
			if (!text.trim()) continue;
			const range = document.createRange();
			range.selectNodeContents(node);
			const box = range.getBoundingClientRect();
			left = Math.min(left, box.left);
			right = Math.max(right, box.right);
		}
		return { pieces, width: right - left };
	});

// PowerPoint draws `cap="small"` lowercase letters as their capitals at a plain 0.8 of the run's
// size, in the font's own capitals; the browser's `font-variant-caps` drew the font's small-cap
// glyphs or its synthesis, at another size and width.
test('small caps draw lowercase letters as capitals at 0.8 of the size', async ({
	page,
}, testInfo) => {
	await loadDeck(page, await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx')));
	const caps = slideElements(page)
		.filter({ hasText: /Small Caps/ })
		.first();
	const reference = slideElements(page)
		.filter({ hasText: /SMALL CAPS/ })
		.first();
	await expect(caps).toBeVisible();
	await expect(reference).toBeVisible();

	const small = await drawn(caps);
	const plain = await drawn(reference);
	// The text stays the source text.
	expect(
		small.pieces
			.map((piece) => piece.text)
			.join('')
			.trim(),
	).toBe('Small Caps');
	const full = small.pieces.find((piece) => piece.text.startsWith('S'))!;
	for (const piece of small.pieces) {
		if (!piece.text.trim()) continue;
		expect(piece.variant).toBe('normal');
		if (/^[a-z]+$/.test(piece.text)) {
			expect(piece.transform).toBe('uppercase');
			expect(piece.size).toBeCloseTo(full.size * 0.8, 1);
		} else {
			expect(piece.size).toBeCloseTo(full.size, 1);
		}
	}
	// The line is as wide as the same capitals drawn at those sizes.
	expect(Math.abs(small.width - plain.width) / plain.width).toBeLessThan(0.005);
});
