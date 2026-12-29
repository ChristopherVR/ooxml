/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * What is selected after Undo and Redo, in every binding, as desktop PowerPoint 16 does it: Undo
 * selects what was selected when the command ran and shows its slide, whatever was selected since;
 * Redo selects what the command left selected.
 *
 * Run: bunx playwright test undo-selection
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { elementWithText, fixture, loadDeck, selectElement } from './support/deck';
import { pressShortcut } from './support/keyboard';

interface ViewerWindow {
	__pptxViewer: {
		getSlides(): { elements: { id: string; text?: string }[] }[];
		getSelectedElementIds(): string[];
	};
}

const selected = (page: Page) =>
	page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.getSelectedElementIds());

const count = (page: Page) =>
	page.evaluate(
		() => (window as unknown as ViewerWindow).__pptxViewer.getSlides()[0]!.elements.length,
	);

test('undo and redo of a deletion restore the selection of the command', async ({ page }) => {
	await loadDeck(page, fixture('format-painter.pptx'));
	const before = await count(page);
	const source = elementWithText(page, 'SOURCE');
	await selectElement(page, source);
	const [id] = await selected(page);
	await page.keyboard.press('Delete');
	await expect.poll(() => count(page)).toBe(before - 1);

	await selectElement(page, elementWithText(page, 'TARGET'));
	const [other] = await selected(page);
	expect(other).not.toBe(id);

	await pressShortcut(page, 'ControlOrMeta+z');
	await expect.poll(() => count(page)).toBe(before);
	await expect.poll(() => selected(page)).toEqual([id]);

	// Selected since: redo still does what the deletion left.
	await selectElement(page, elementWithText(page, 'TARGET'));
	await pressShortcut(page, 'ControlOrMeta+y');
	await expect.poll(() => count(page)).toBe(before - 1);
	await expect.poll(() => selected(page)).toEqual([]);
});
