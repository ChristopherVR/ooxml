/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A host's spelling and grammar findings in the text box being edited, in every binding. The demos
 * use a small sample service for `?proofing=1`; the marks are CSS custom highlights, shared by
 * `render/inline-proofing.ts`.
 *
 * Run: bunx playwright test inline-proofing
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { elementWithText, fixture, loadDeck, selectElement } from './support/deck';

interface ViewerWindow {
	__pptxViewer: {
		getSlides(): { elements: { id: string; text?: string }[] }[];
		updateElement(id: string, patch: Record<string, unknown>): void;
	};
}

const TEXT = 'We recieve teh draft. She go through it.';
const editor = (page: Page) => page.locator('[data-inline-editor]');
const menu = (page: Page) => page.locator('pptx-ui-context-menu');
const marked = (page: Page, kind: 'spelling' | 'grammar') =>
	page.evaluate(
		(name) =>
			[...((CSS.highlights.get(name) ?? []) as Iterable<Range>)].map((range) => range.toString()),
		`ooxml-${kind}-mark`,
	);

async function editText(page: Page, path: string): Promise<void> {
	await loadDeck(page, fixture('format-painter.pptx'), path);
	await page.evaluate((text) => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const box = viewer.getSlides()[0]!.elements.find((el) => el.text?.includes('SOURCE'))!;
		viewer.updateElement(box.id, { text, textSegments: [{ text, style: { fontSize: 14 } }] });
	}, TEXT);
	const target = elementWithText(page, 'recieve');
	await selectElement(page, target);
	await target.dblclick();
	await expect(editor(page)).toBeFocused();
}

test('marks findings, applies one as a single undo step and keeps the text clean', async ({
	page,
}) => {
	await editText(page, '/?proofing=1');
	await expect.poll(() => marked(page, 'spelling')).toEqual(['recieve', 'teh']);
	expect(await marked(page, 'grammar')).toEqual(['She go']);
	await expect(editor(page)).toHaveAttribute('spellcheck', 'false');

	await page.keyboard.press('Control+Home');
	await page.keyboard.press('Alt+F7');
	await expect(menu(page).getByRole('menuitem', { name: 'receive' })).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(editor(page)).toContainText('We receive teh draft');
	await expect.poll(() => marked(page, 'spelling')).toEqual(['teh']);
	await page.keyboard.press('Control+z');
	await expect(editor(page)).toContainText('We recieve teh draft');
});

test('leaves the word being typed alone until the caret moves on', async ({ page }) => {
	await editText(page, '/?proofing=1');
	await expect.poll(() => marked(page, 'spelling')).toEqual(['recieve', 'teh']);
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' seperate');
	await page.waitForTimeout(1_000);
	expect(await marked(page, 'spelling')).toEqual(['recieve', 'teh']);
	await page.keyboard.type(' x');
	await expect.poll(() => marked(page, 'spelling')).toEqual(['recieve', 'teh', 'seperate']);
});

test('marks nothing for a host without a service', async ({ page }) => {
	await editText(page, '/');
	await page.waitForTimeout(1_000);
	expect(await marked(page, 'spelling')).toEqual([]);
});
