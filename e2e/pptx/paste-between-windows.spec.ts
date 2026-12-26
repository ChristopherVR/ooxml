/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Elements copied in one browser window and pasted in another one: they arrive as they are, with their
 * parts. The host can switch that off on either side, what was copied last is pasted, and what another
 * page put there in their place is not taken.
 *
 * Run: bunx playwright test paste-between-windows
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';

import { elementWithText, fixture, loadDeck, selectElement, slideStage } from './support/deck';
import { pressShortcut } from './support/keyboard';

/** One slide with "SOURCE" and "TARGET". */
const TWO_SHAPES = fixture('format-painter.pptx');
const CHARTS = fixture('chart-data-fidelity.pptx');
const FORMAT = 'web application/x-pptx-viewer-elements+json';

test.use({ viewport: { width: 1440, height: 900 } });
test.beforeEach(async ({ context }) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
});

const types = (page: Page) =>
	page.evaluate(() =>
		window.__pptxViewer
			.getElements(window.__pptxViewer.getActiveSlideIndex())
			.map(({ type }) => type as string),
	);

/** The format that viewers in other windows take, as text; `undefined` when it is not there. */
const offered = (page: Page) =>
	page.evaluate(async (format) => {
		const items = await navigator.clipboard.read();
		const item = items.find((one) => one.types.includes(format));
		return item && (await (await item.getType(format)).text());
	}, FORMAT);

const setAllowed = (page: Page, allowed: boolean) =>
	page.evaluate(
		(off) => {
			window.__pptxViewer.setCustomization({ disabledFeatures: off });
		},
		allowed ? [] : (['copyBetweenWindows'] as const),
	);

/** Bring `page` to the front, as a person who goes to that window; the other one loses the focus. */
async function goTo(page: Page, from: Page): Promise<void> {
	await from.evaluate(() => window.dispatchEvent(new Event('blur')));
	await page.bringToFront();
}

async function copySelection(page: Page): Promise<void> {
	await page.evaluate(() => navigator.clipboard.writeText('before'));
	await pressShortcut(page, 'ControlOrMeta+c');
	await expect
		.poll(
			() =>
				page.evaluate(async () => {
					const items = await navigator.clipboard.read();
					return items.flatMap((item) => [...item.types]);
				}),
			{ timeout: 20_000 },
		)
		.toContain('image/png');
}

async function selectChart(page: Page): Promise<void> {
	const id = await page.evaluate(() => {
		const api = window.__pptxViewer;
		const elements = api.getElements(api.getActiveSlideIndex());
		return elements.find(({ type }) => type === 'chart')!.id;
	});
	await selectElement(page, slideStage(page).locator(`[data-element-id="${id}"]`).first());
}

test('a chart goes to another window with its workbook, and nothing about its file', async ({
	page,
	context,
}) => {
	await loadDeck(page, CHARTS);
	const other = await context.newPage();
	await loadDeck(other, TWO_SHAPES);
	const before = await types(other);
	// Copied earlier there, so older than the chart.
	await selectElement(other, elementWithText(other, 'SOURCE'));
	await copySelection(other);

	await goTo(page, other);
	await selectChart(page);
	await copySelection(page);
	const text = (await offered(page))!;
	expect(text.length).toBeGreaterThan(100);
	expect(text).not.toContain('chart-data-fidelity');
	expect(text).not.toMatch(/[a-z]:\\\\|file:|embeddedWorkbookData/iu);

	await goTo(other, page);
	await pressShortcut(other, 'ControlOrMeta+v');
	await expect.poll(() => types(other)).toEqual([...before, 'chart']);
	// It is this window's own copy now, for the Paste button as well.
	await other.locator('[data-ribbon-control="home.clipboard.paste"]').click();
	await expect.poll(() => types(other)).toEqual([...before, 'chart', 'chart']);

	const saved = await other.evaluate(async () => {
		const bytes = await window.__pptxViewer.getContent();
		let binary = '';
		for (const byte of new Uint8Array(bytes)) binary += String.fromCharCode(byte);
		return btoa(binary);
	});
	const parts = Object.keys((await JSZip.loadAsync(saved, { base64: true })).files);
	expect(parts.filter((name) => /^ppt\/charts\/[^/]+\.xml$/u.test(name)).length).toBeGreaterThan(0);
	expect(parts.filter((name) => name.endsWith('.xlsx')).length).toBeGreaterThan(0);
});

test('the Paste button takes a shape from another window', async ({ page, context }) => {
	await loadDeck(page, TWO_SHAPES);
	const other = await context.newPage();
	await loadDeck(other, CHARTS);
	const before = await types(other);
	await goTo(page, other);
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await copySelection(page);
	await goTo(other, page);
	await other.locator('[data-ribbon-control="home.clipboard.paste"]').click();
	await expect.poll(async () => (await types(other)).length).toBe(before.length + 1);
	await expect(elementWithText(other, 'SOURCE')).toBeVisible();
	expect((await types(other)).at(-1)).toBe((await types(page))[0]);
});

test('the host can switch it off where it is copied and where it is pasted', async ({
	page,
	context,
}) => {
	await loadDeck(page, CHARTS);
	const other = await context.newPage();
	await loadDeck(other, TWO_SHAPES);
	const before = await types(other);
	await setAllowed(other, false);

	await goTo(page, other);
	await selectChart(page);
	await copySelection(page);
	expect(await offered(page)).toBeTruthy();
	await goTo(other, page);
	await pressShortcut(other, 'ControlOrMeta+v');
	await expect.poll(async () => (await types(other)).length).toBe(before.length + 1);
	expect((await types(other)).at(-1)).not.toBe('chart');

	await goTo(page, other);
	await setAllowed(page, false);
	await selectChart(page);
	await copySelection(page);
	expect(await offered(page)).toBeUndefined();
});

test('what another page writes in that format is not trusted', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	const before = await types(page);
	const write = (value: unknown) =>
		page.evaluate(
			async ([format, json]) => {
				const html = '<div data-office-elements data-office-copy="copy-x"><p>Fallback</p></div>';
				await navigator.clipboard.write([
					new ClipboardItem({
						'text/plain': new Blob(['Fallback'], { type: 'text/plain' }),
						'text/html': new Blob([html], { type: 'text/html' }),
						[format!]: new Blob([json!], { type: format!.slice(4) }),
					}),
				]);
				window.dispatchEvent(new Event('blur'));
			},
			[FORMAT, JSON.stringify(value)],
		);
	const box = { x: 10, y: 10, width: 90, height: 40 };
	await write({ v: 1, elements: [{ id: 'a', type: 'ole', ...box }], leftOut: [] });
	await slideStage(page).click({ position: { x: 5, y: 5 } });
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect.poll(() => types(page)).toEqual([...before, 'text']);

	// A picture that names a server: the picture is not asked for.
	let asked = false;
	await page.route('https://pictures.test/**', (route) => {
		asked = true;
		return route.abort();
	});
	const shapeStyle = { fillMode: 'image', fillImageUrl: 'https://pictures.test/a.png' };
	const shape = { id: 'b', type: 'shape', shapeType: 'rect', ...box, shapeStyle };
	await write({ v: 1, elements: [shape], leftOut: [] });
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect.poll(() => types(page)).toEqual([...before, 'text', 'shape']);
	expect(asked).toBe(false);
});
