/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { expect, test, type Locator, type Page } from '@playwright/test';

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

type Drawn = Awaited<ReturnType<typeof drawn>>['pieces'];

/** Lowercase pieces are capitals at 0.8 of the capitals' size; nothing uses small-cap glyphs. */
function expectSmallCaps(pieces: Drawn): void {
	const full = pieces.find((piece) => /^\p{Lu}/u.test(piece.text.trim()))!;
	for (const piece of pieces) {
		if (!piece.text.trim()) continue;
		expect(piece.variant).toBe('normal');
		if (/^[a-z]+$/.test(piece.text)) {
			expect(piece.transform).toBe('uppercase');
			expect(piece.size).toBeCloseTo(full.size * 0.8, 1);
		} else {
			expect(piece.size).toBeCloseTo(full.size, 1);
		}
	}
}

const open = async (page: Page, path: string, text: RegExp) => {
	await loadDeck(page, path);
	const host = slideElements(page).filter({ hasText: text }).first();
	await expect(host).toBeVisible();
	return host;
};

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
	expectSmallCaps(small.pieces);
	// The line is as wide as the same capitals drawn at those sizes.
	expect(Math.abs(small.width - plain.width) / plain.width).toBeLessThan(0.005);
});

test('small caps draw in a table cell and after a tab stop as in shape text', async ({
	page,
}, testInfo) => {
	const path = await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx'));
	const cell = await open(page, path, /Cell Caps/);
	const cellPieces = (await drawn(cell)).pieces;
	expect(
		cellPieces
			.map((piece) => piece.text)
			.join('')
			.trim(),
	).toBe('Cell Caps');
	expect(cellPieces.some((piece) => piece.text === 'ell')).toBe(true);
	expectSmallCaps(cellPieces);
	const tabbed = slideElements(page).filter({ hasText: /Tab/ }).first();
	const tabPieces = (await drawn(tabbed)).pieces;
	expect(tabPieces.some((piece) => piece.text === 'caps')).toBe(true);
	expectSmallCaps(tabPieces);
});

// PowerPoint draws a small-caps run's underline once, at the run's full size (its PDF: one 2.88 pt
// line under 40 pt Arial small caps, as under 40 pt capitals; 32 pt has 2.4 pt). The browser draws
// an underline declared on an element through its smaller descendants at that element's size, so
// every letter's underline must come from an element at the full size, never from a smaller part
// that declares its own (which draws a thinner line at another height: a step).
test('a small caps underline is drawn once at the full size', async ({ page }, testInfo) => {
	const host = await open(
		page,
		await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx')),
		/Underlined/,
	);
	const owners = await host.evaluate((root) => {
		const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
		const out: { text: string; size: number; ownerSize: number }[] = [];
		for (let node = walker.nextNode(); node; node = walker.nextNode()) {
			const text = node.textContent ?? '';
			if (!text.trim()) continue;
			let owner: Element | null = node.parentElement;
			while (
				owner &&
				owner !== root &&
				!getComputedStyle(owner).textDecorationLine.includes('underline')
			) {
				owner = owner.parentElement;
			}
			out.push({
				text,
				size: Number.parseFloat(getComputedStyle(node.parentElement!).fontSize),
				ownerSize: owner ? Number.parseFloat(getComputedStyle(owner).fontSize) : 0,
			});
		}
		return out;
	});
	expect(owners.map((owner) => owner.text).join('')).toBe('Underlined');
	const full = owners[0]!.size;
	expect(owners.some((owner) => owner.size < full)).toBe(true);
	for (const owner of owners) {
		expect(owner.ownerSize).toBeCloseTo(full, 1);
	}
});

// Typing into a small-caps run keeps the source text and draws each new letter as view mode
// does: a capital at full size, a lowercase letter as a capital at 0.8.
test('typing into small caps re-splits the run and keeps the typed text', async ({
	page,
}, testInfo) => {
	const caps = await open(
		page,
		await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx')),
		/Small Caps/,
	);
	await caps.dblclick();
	const editor = page.locator('[data-inline-editor]');
	await expect(editor).toBeVisible();
	await page.keyboard.press('End');
	await page.keyboard.type('Xy');
	const parts = await editor.evaluate((root) =>
		[...root.querySelectorAll('[data-pptx-caps-part]')].map((part) => [
			part.textContent,
			part.getAttribute('data-pptx-caps-part'),
		]),
	);
	expect(parts.slice(-2)).toEqual([
		['X', ''],
		['y', 'small'],
	]);
	await expect(editor).toHaveText('Small CapsXy');
	await page.keyboard.press('Escape');
	await expect(editor).toBeHidden();
	await expect(slideElements(page).filter({ hasText: /Small CapsXy/ })).toHaveCount(1);
});

// PowerPoint draws a struck small-caps run's strike once, at the run's full size and height (its
// PDF of 40 pt Arial: one 2.04 pt line whose top is 10.32 pt above the baseline, as for plain
// capitals). A line-through carried into a smaller part is drawn lower by Chromium, so the run
// draws the line itself (a background at the font's strikeout metrics) and no part declares one.
test('a small caps strikethrough is one line at the full size', async ({ page }, testInfo) => {
	const host = await open(
		page,
		await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx')),
		/Struck Caps/,
	);
	const report = await host.evaluate((root) => {
		const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
		const out: { text: string; struck: boolean; layer: string; layerSize: number }[] = [];
		for (let node = walker.nextNode(); node; node = walker.nextNode()) {
			const text = node.textContent ?? '';
			if (!text.trim()) continue;
			let struck = false;
			let layer: Element | null = null;
			for (let el = node.parentElement; el && el !== root; el = el.parentElement) {
				const style = getComputedStyle(el);
				struck ||= style.textDecorationLine.includes('line-through');
				if (!layer && style.backgroundImage.includes('gradient')) layer = el;
			}
			out.push({
				text,
				struck,
				layer: layer ? getComputedStyle(layer).backgroundPositionY : '',
				layerSize: layer ? Number.parseFloat(getComputedStyle(layer).fontSize) : 0,
			});
		}
		return out;
	});
	expect(report.map((part) => part.text).join('')).toBe('StruckCaps');
	const full = report[0]!.layerSize;
	for (const part of report) {
		expect(part.struck).toBe(false);
		expect(part.layer).not.toBe('');
		// Every letter's line comes from an element at the run's full size, at one height.
		expect(part.layerSize).toBeCloseTo(full, 1);
		expect(part.layer).toBe(report[0]!.layer);
	}
});

// PowerPoint kerns the pair across a small-caps size change at the size of its first letter (COM
// BoundWidth, 40 pt Arial, kern="1200": "Av" narrows the A by the A-V pair, 2.97 pt), which a
// browser does not do across two elements: the part before the boundary carries it.
test('a small caps pair across a size change is kerned as PowerPoint kerns it', async ({
	page,
}, testInfo) => {
	const host = await open(
		page,
		await writeSmallCapsDeck(testInfo.outputPath('small-caps.pptx')),
		/Av To/,
	);
	const margins = await host.evaluate((root) => {
		const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
		const out: Record<string, number> = {};
		for (let node = walker.nextNode(); node; node = walker.nextNode()) {
			const text = (node.textContent ?? '').trim();
			if (text) out[text] = Number.parseFloat(getComputedStyle(node.parentElement!).marginRight);
		}
		return out;
	});
	// "A" (40 pt) before the small "V" in the kerned run: tightened by the A-V pair.
	expect(margins.A).toBeLessThan(-1);
	// "T" before the small "O" in the run with kern="0": not kerned.
	expect(margins.T ?? 0).toBe(0);
});
