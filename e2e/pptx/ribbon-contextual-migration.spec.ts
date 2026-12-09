/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright API */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { savePptxViaBackstage } from './save-pptx';
import { elementsOfType, elementWithText, fixture, loadDeck, selectElement } from './support/deck';
import { formatSection, openFormatSection } from './support/format-pane';
import { revealRibbonControl } from './support/ribbon-fold';

test.use({ viewport: { width: 1440, height: 900 } });
test('every contextual tab uses shared groups and gallery views', async ({ page }, info) => {
	for (const [type, tab] of [
		['shape', 'shapeFormat'],
		['image', 'pictureFormat'],
		['table', 'tableDesign'],
		['chart', 'chartDesign'],
		['smartArt', 'smartArtDesign'],
	] as const) {
		await loadDeck(
			page,
			fixture(type === 'smartArt' ? 'smartart-build-reveal.pptx' : 'ribbon-galleries.pptx'),
		);
		const element =
			type === 'shape'
				? elementWithText(page, 'GALLERY SHAPE')
				: type === 'table'
					? elementWithText(page, '2B')
					: type === 'smartArt'
						? elementWithText(page, 'Alpha')
						: elementsOfType(page, type).first();
		if (type === 'shape') await element.click();
		else await selectElement(page, element);
		const button = page.locator(`[data-ribbon-contextual-tab="${tab}"]`).first();
		await expect(button).toBeVisible();
		await button.click();
		const groups = page.locator(`pptx-ui-ribbon-group[data-ribbon-group^="${tab}."]`);
		// Rendering the tab's groups can lag the click by a frame (Angular), so wait for them.
		await expect(groups.first()).toBeAttached();
		const galleries = groups.locator('pptx-ui-ribbon-gallery');
		await expect(galleries.first()).toBeAttached();
		for (const group of await groups.all()) {
			await expect(group).toHaveAttribute('role', 'group');
			await expect(group).toHaveAttribute('aria-label', /.+/u);
		}
		for (const gallery of await galleries.all()) {
			await expect(gallery.locator('[data-ribbon-gallery]')).toBeVisible();
		}
		await page.screenshot({ path: info.outputPath(`${tab}.png`) });
	}
});

async function shapeSizeFields(page: Page, deck: string) {
	await loadDeck(page, deck);
	await elementWithText(page, 'GALLERY SHAPE').click();
	await page.locator('[data-ribbon-contextual-tab="shapeFormat"]').first().click();
	// The Size group can fold into a single button on narrower ribbons.
	const height = page.locator('[data-ribbon-control="shapeFormat.size.height"] input');
	const width = page.locator('[data-ribbon-control="shapeFormat.size.width"] input');
	await revealRibbonControl(height);
	return { height, width };
}

test('Shape Format edits and saves a shape’s exact height and width', async ({ page }, info) => {
	const { height, width } = await shapeSizeFields(page, fixture('ribbon-galleries.pptx'));
	await expect(height).toHaveValue('140');
	await expect(width).toHaveValue('240');
	await height.fill('120');
	await height.press('Tab');
	await width.fill('280');
	await width.press('Tab');

	const file = info.outputPath('shape-size.pptx');
	await (await savePptxViaBackstage(page)).saveAs(file);
	// Reopening in a fresh viewer ensures it reads the downloaded file, not editor session state.
	const context = page.context();
	await page.close();
	const reopened = await shapeSizeFields(await context.newPage(), file);
	await expect(reopened.height).toHaveValue('120');
	await expect(reopened.width).toHaveValue('280');
});

test('Shape Format Alt Text reveals, edits and saves the selected shape description', async ({
	page,
}, info) => {
	const deck = fixture('ribbon-galleries.pptx');
	await loadDeck(page, deck);
	await elementWithText(page, 'GALLERY SHAPE').click();
	await page.locator('[data-ribbon-contextual-tab="shapeFormat"]').first().click();
	const command = page.locator('[data-ribbon-control="shapeFormat.accessibility.altText"]');
	await expect(command).toBeAttached();
	await revealRibbonControl(command);
	await command.getByRole('button', { name: 'Alt Text' }).click();

	const description = 'Yellow alert: stock is running low.';
	const section = formatSection(page, 'altText');
	await expect(section).toHaveAttribute('open', '');
	await expect(section.locator('summary')).toBeFocused();
	const field = section.getByPlaceholder('Describe this element for accessibility');
	await field.fill(description);
	await field.press('Tab');

	const file = info.outputPath('shape-alt-text.pptx');
	await (await savePptxViaBackstage(page)).saveAs(file);
	const context = page.context();
	await page.close();
	const reopened = await context.newPage();
	await loadDeck(reopened, file);
	await elementWithText(reopened, 'GALLERY SHAPE').click();
	const reopenedSection = await openFormatSection(reopened, 'altText');
	await expect(
		reopenedSection.getByPlaceholder('Describe this element for accessibility'),
	).toHaveValue(description);
});
