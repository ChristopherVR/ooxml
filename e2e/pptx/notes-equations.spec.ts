/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright owns test and expect */
/**
 * Equations in the speaker notes, run identically against every framework demo: added at the caret
 * without a paragraph of their own, kept by the plain notes field, and edited in a dialog that
 * Escape closes before the Notes Page under it.
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { loadDeck, ribbon, slideStage } from './support/deck';
import { selectRibbonTab } from './support/render-ready';

test.use({ viewport: { width: 1440, height: 900 } });

const dialog = (page: Page) => page.getByRole('dialog', { name: /^(?:Insert|Edit) Equation$/iu });
const notesPage = (page: Page) => page.locator('pptx-ui-notes-page');
const rich = (page: Page) => page.locator('#slide-notes-content [contenteditable="true"]').first();
const plain = (page: Page) => page.locator('#slide-notes-content textarea[name="slide-notes"]');

async function write(page: Page, field: Locator, text: string): Promise<void> {
	await field.click();
	await page.keyboard.press('ControlOrMeta+A');
	await page.keyboard.type(text);
}

/** Alt+= at the caret, and `latex` as the answer. */
async function addEquation(page: Page, latex: string): Promise<void> {
	await page.keyboard.press('Alt+=');
	await expect(dialog(page)).toBeVisible();
	await dialog(page).locator('textarea').fill(latex);
	await expect(dialog(page).locator('math').first()).toContainText('z');
	await dialog(page)
		.getByRole('button', { name: /^Insert$/iu })
		.click();
	await expect(dialog(page)).toBeHidden();
}

async function openNotes(page: Page): Promise<void> {
	await loadDeck(page);
	await slideStage(page).waitFor();
	await page
		.getByRole('button', { name: /^toggle notes$/iu })
		.first()
		.focus();
	await page.keyboard.press('Enter');
	await expect(rich(page)).toBeVisible();
}

for (const [place, keys, expected] of [
	['end', 'End', /^abcz\s*more$/u],
	['start', 'Home', /^z\s*moreabc$/u],
] as const) {
	test(`adds an equation at the ${place} of a paragraph, and typing goes on after it`, async ({
		page,
	}) => {
		await openNotes(page);
		const field = rich(page);
		await write(page, field, 'abc');
		await page.keyboard.press(keys);
		await addEquation(page, 'z');
		await page.keyboard.type('more');
		await expect(field.locator('> *')).toHaveCount(1);
		await expect(field.locator('[contenteditable="false"] math')).toHaveCount(1);
		await expect(field.locator('[contenteditable="false"]')).not.toContainText('more');
		await expect(field).toHaveText(expected);
	});
}

test('gives an equation back when its deletion in the plain notes field is undone', async ({
	page,
}) => {
	await openNotes(page);
	await write(page, rich(page), 'If ');
	await addEquation(page, 'z');
	const mode = (name: string) =>
		page
			.getByRole('toolbar', { name: 'Notes formatting' })
			.getByRole('button', { name, exact: true });
	await mode('Plain editor').click();
	await expect(plain(page)).toHaveValue('If [Equation]');
	expect(await plain(page).inputValue()).not.toContain('\u00A0');
	await plain(page).click();
	await page.keyboard.press('ControlOrMeta+A');
	await page.keyboard.press('Delete');
	await expect(plain(page)).toHaveValue('');
	await page.keyboard.press('ControlOrMeta+Z');
	await expect(plain(page)).toHaveValue('If [Equation]');
	await mode('Rich editor').click();
	await expect(rich(page).locator('[contenteditable="false"] math')).toHaveCount(1);
});

test('closes the equation dialog with Escape, and then the Notes Page', async ({ page }) => {
	await loadDeck(page);
	await selectRibbonTab(page, 'View');
	await ribbon(page)
		.locator('[data-ribbon-control="view.presentationViews.notesPage"]')
		.getByRole('button')
		.click();
	const field = notesPage(page).getByRole('textbox');
	await write(page, field, 'If ');
	await addEquation(page, 'z');
	await page.keyboard.press('F2');
	await expect(dialog(page)).toBeVisible();
	await dialog(page).locator('textarea').focus();
	await page.keyboard.press('Escape');
	await expect(dialog(page)).toBeHidden();
	await expect(notesPage(page)).toHaveCount(1);
	// The caret is where it was.
	await page.keyboard.type('!');
	// A space that is typed is a space, not the no-break space of a field that collapses them.
	await expect(field).toHaveText(/^If z\s*!$/u);
	await page.keyboard.press('Escape');
	await expect(notesPage(page)).toHaveCount(0);
});
