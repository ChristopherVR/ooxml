/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Pasting from other applications, framework-neutral:
 *
 * - formatted HTML pasted onto the slide (no text box being edited) becomes one new text box
 *   in the middle of the slide, holding the runs, bullets, numbering and links, and one Undo
 *   removes it; Ctrl+Shift+V pastes the text alone;
 * - a rich paste into a text box being edited is one Undo step, also after typing in the box
 *   (the typing stays as its own step, as in PowerPoint);
 * - the ribbon's Paste button does the same while nothing was copied in the viewer, also into the
 *   text box being edited, and says so when the browser refuses;
 * - Cut and Paste take the whole selection, one Undo step each;
 * - copying a slide offers a picture of it (`image/png`) to other applications beside the
 *   package, rendered by the shared slide exporter in every binding.
 *
 * Run: bunx playwright test clipboard-paste-undo
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import type { PowerPointViewerAPI } from 'pptx-viewer-shared';

import {
	elementWithText,
	fixture,
	loadDeck,
	selectElement,
	settledBox,
	slideElements,
	slideStage,
} from './support/deck';
import { pressShortcut } from './support/keyboard';

declare global {
	interface Window {
		__pptxViewer: PowerPointViewerAPI;
	}
}

/** A one-slide deck holding exactly two shapes, "SOURCE" and "TARGET". */
const TWO_SHAPES = fixture('format-painter.pptx');

const RICH_HTML =
	'<p><b>Pasted</b> lead</p><ul><li>Dot item</li></ul><ol><li>Numbered item</li></ol>' +
	'<p><a href="https://example.com/">Link item</a></p>';
const RICH_TEXT = 'Pasted lead\nDot item\nNumbered item\nLink item';

interface Run {
	text: string;
	bold: boolean;
	bullet: boolean;
	numbered: boolean;
	link: string | undefined;
}

async function writeHtmlClipboard(page: Page, html: string, text: string): Promise<void> {
	await page.evaluate(
		async ([markup, plain]) => {
			await navigator.clipboard.write([
				new ClipboardItem({
					'text/html': new Blob([markup], { type: 'text/html' }),
					'text/plain': new Blob([plain], { type: 'text/plain' }),
				}),
			]);
		},
		[html, text] as const,
	);
}

/** The model of the element whose text contains `needle`, with its runs and box. */
async function modelOf(page: Page, needle: string) {
	return page.evaluate((text) => {
		const api = window.__pptxViewer;
		const element = api
			.getElements(api.getActiveSlideIndex())
			.find((candidate) => (candidate as { text?: string }).text?.includes(text)) as
			| {
					text?: string;
					textSegments?: {
						text: string;
						style?: { bold?: boolean; hyperlink?: string };
						bulletInfo?: { char?: string; autoNumType?: string };
					}[];
			  }
			| undefined;
		if (!element) return null;
		return {
			text: element.text,
			runs: (element.textSegments ?? []).map((segment) => ({
				text: segment.text,
				bold: segment.style?.bold === true,
				bullet: Boolean(segment.bulletInfo?.char),
				numbered: Boolean(segment.bulletInfo?.autoNumType),
				link: segment.style?.hyperlink,
			})) as Run[],
		};
	}, needle);
}

test.beforeEach(async ({ context }) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
});

test('formatted HTML pasted onto the slide makes one centred text box that one Undo removes', async ({
	page,
}) => {
	await loadDeck(page, TWO_SHAPES);
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await writeHtmlClipboard(page, RICH_HTML, RICH_TEXT);
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect(slideElements(page)).toHaveCount(3);
	await expect(elementWithText(page, 'Numbered item')).toBeVisible();

	const model = await modelOf(page, 'Dot item');
	expect(model?.text).toBe(RICH_TEXT);
	const run = (text: string) => model?.runs.find((candidate) => candidate.text === text);
	expect(run('Pasted')?.bold).toBe(true);
	expect(run('Dot item')?.bullet).toBe(true);
	expect(run('Numbered item')?.numbered).toBe(true);
	expect(run('Link item')?.link).toBe('https://example.com/');
	const stage = await settledBox(slideStage(page), 'the slide has no box');
	const box = await settledBox(elementWithText(page, 'Numbered item'), 'the pasted box has no box');
	expect(Math.abs(box.x + box.width / 2 - (stage.x + stage.width / 2))).toBeLessThan(3);
	expect(Math.abs(box.y + box.height / 2 - (stage.y + stage.height / 2))).toBeLessThan(3);

	await pressShortcut(page, 'ControlOrMeta+z');
	await expect(slideElements(page)).toHaveCount(2);
	await pressShortcut(page, 'ControlOrMeta+Shift+z');
	await expect(slideElements(page)).toHaveCount(3);
});

test('Ctrl+Shift+V onto the slide pastes the text alone', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await pressShortcut(page, 'Escape');
	await writeHtmlClipboard(page, RICH_HTML, RICH_TEXT);
	await pressShortcut(page, 'ControlOrMeta+Shift+v');
	await expect(slideElements(page)).toHaveCount(3);
	const model = await modelOf(page, 'Dot item');
	expect(model?.text).toBe(RICH_TEXT);
	expect(model?.runs.some((run) => run.bold || run.bullet || run.numbered || run.link)).toBe(false);
});

test('a rich paste into a text box being edited is one Undo step', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await elementWithText(page, 'TARGET').dblclick();
	const editor = page.locator('[data-inline-editor]').first();
	await expect(editor).toBeVisible();
	await editor.press('ControlOrMeta+End');
	await writeHtmlClipboard(page, '<p><b>Rich</b> tail</p>', 'Rich tail');
	await editor.press('ControlOrMeta+v');
	await expect.poll(async () => (await modelOf(page, 'Rich tail'))?.text).toBe('TARGETRich tail');
	const reopened = page.locator('[data-inline-editor]').first();
	await expect(reopened).toBeFocused();
	await reopened.press('Escape');
	await expect(page.locator('[data-inline-editor]')).toHaveCount(0);
	await pressShortcut(page, 'ControlOrMeta+z');
	await expect.poll(async () => (await modelOf(page, 'TARGET'))?.text).toBe('TARGET');
	await expect(slideStage(page)).not.toContainText('Rich tail');
});

test('typing then a rich paste undoes the paste first and the typing next', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await elementWithText(page, 'TARGET').dblclick();
	const editor = page.locator('[data-inline-editor]').first();
	await expect(editor).toBeVisible();
	await editor.press('ControlOrMeta+End');
	await page.keyboard.type('XY');
	await writeHtmlClipboard(page, '<p><b>Rich</b> tail</p>', 'Rich tail');
	await editor.press('ControlOrMeta+v');
	await expect.poll(async () => (await modelOf(page, 'Rich tail'))?.text).toBe('TARGETXYRich tail');
	const reopened = page.locator('[data-inline-editor]').first();
	await expect(reopened).toBeFocused();
	await reopened.press('Escape');
	await expect(page.locator('[data-inline-editor]')).toHaveCount(0);
	await pressShortcut(page, 'ControlOrMeta+z');
	await expect.poll(async () => (await modelOf(page, 'TARGET'))?.text).toBe('TARGETXY');
	await pressShortcut(page, 'ControlOrMeta+z');
	await expect.poll(async () => (await modelOf(page, 'TARGET'))?.text).toBe('TARGET');
});

const pasteButton = (page: Page) => page.locator('[data-ribbon-control="home.clipboard.paste"]');

test('the Paste button pastes what another application copied', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await writeHtmlClipboard(page, RICH_HTML, RICH_TEXT);
	await pasteButton(page).click();
	await expect(slideElements(page)).toHaveCount(3);
	const model = await modelOf(page, 'Dot item');
	expect(model?.runs.find((run) => run.text === 'Pasted')?.bold).toBe(true);

	await elementWithText(page, 'TARGET').dblclick();
	const editor = page.locator('[data-inline-editor]').first();
	await expect(editor).toBeVisible();
	await editor.press('ControlOrMeta+End');
	await writeHtmlClipboard(page, 'plain', ' again');
	await pasteButton(page).click();
	await expect(editor).toContainText('TARGET again');
	await editor.press('Escape');
	await expect(slideElements(page)).toHaveCount(3);
});

test('the Paste button says so when the browser refuses the clipboard', async ({ page }) => {
	await page.addInitScript(() => {
		Object.defineProperty(Clipboard.prototype, 'read', {
			value: () => Promise.reject(new DOMException('no', 'NotAllowedError')),
		});
	});
	await loadDeck(page, TWO_SHAPES);
	await pasteButton(page).click();
	await expect(page.getByText(/did not let the presentation read the clipboard/u)).toBeVisible();
	await expect(slideElements(page)).toHaveCount(2);
});

test('Cut and Paste take the whole selection, one Undo step each', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await pressShortcut(page, 'ControlOrMeta+a');
	await pressShortcut(page, 'ControlOrMeta+x');
	await expect(slideElements(page)).toHaveCount(0);
	await pressShortcut(page, 'ControlOrMeta+z');
	await expect(slideElements(page)).toHaveCount(2);
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect(slideElements(page)).toHaveCount(4);
	for (const text of ['SOURCE', 'TARGET']) {
		await expect(slideElements(page).filter({ hasText: text })).toHaveCount(2);
	}
	// Both copies are selected: Delete removes them and leaves the originals.
	await pressShortcut(page, 'Delete');
	await expect(slideElements(page)).toHaveCount(2);
	await pressShortcut(page, 'ControlOrMeta+z');
	await pressShortcut(page, 'ControlOrMeta+z');
	await expect(slideElements(page)).toHaveCount(2);
});

test('copying a slide offers a picture of it to other applications', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await page
		.getByRole('button', { name: /slide sorter/iu })
		.last()
		.click();
	const tiles = page.locator('[data-pptx-chrome="sorter-tile"]');
	await tiles.nth(0).click();
	await page.getByRole('button', { name: 'Copy slides to system clipboard', exact: true }).click();
	await expect(page.getByText('Slides copied', { exact: true })).toBeVisible();
	const picture = await page.evaluate(async () => {
		const [item] = await navigator.clipboard.read();
		if (!item?.types.includes('image/png')) return null;
		const bitmap = await createImageBitmap(await item.getType('image/png'));
		return { width: bitmap.width, height: bitmap.height, types: [...item.types] };
	});
	expect(picture?.types).toEqual(expect.arrayContaining(['image/png', 'text/plain']));
	expect(picture!.width).toBeGreaterThan(100);
	expect(picture!.width / picture!.height).toBeCloseTo(16 / 9, 1);
});
