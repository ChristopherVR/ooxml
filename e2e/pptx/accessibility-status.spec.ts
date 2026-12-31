/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * File > Options > Accessibility > "Show accessibility status in the status bar" in every binding:
 * the bar checks the deck while the user works, a click lists the findings, and the option removes it.
 */
import { expect, test } from '@playwright/test';

import { fixture, loadDeck, SAMPLE_DECK } from './support/deck';
import { openOptionsDialog, optionsAction, optionsCategory } from './support/settings-dialog';

test.use({ viewport: { width: 1440, height: 900 } });

test('the status bar shows the accessibility result and opens the findings', async ({
	page,
}, info) => {
	await page.goto('/');
	await loadDeck(page, SAMPLE_DECK);
	const status = page
		.locator('pptx-ui-status-bar')
		.getByRole('button', { name: /^Accessibility:/u });
	await expect(status).toHaveText('Accessibility: Investigate');
	// The dark theme reaches the bar itself, or its light text would stand on a light bar.
	const [red] = await page.locator('pptx-ui-status-bar').evaluate((bar) =>
		getComputedStyle(bar)
			.backgroundColor.match(/[\d.]+/gu)!
			.map(Number),
	);
	expect(red).toBeLessThan(100);
	await status.click();
	await expect(page.getByText('Missing slide title').first()).toBeVisible();
	await page.screenshot({ path: info.outputPath('findings.png') });

	const dialog = await openOptionsDialog(page, ['Options']);
	await optionsCategory(dialog, 'Accessibility').click();
	// The panes are slotted into the shared dialog, outside the role=dialog box.
	await page
		.locator('pptx-ui-options-dialog')
		.getByRole('checkbox', { name: /accessibility status/iu })
		.uncheck();
	await optionsAction(dialog, 'OK').click();
	await expect(status).toHaveCount(0);
});

test('a deck with titles is not reported for missing them', async ({ page }) => {
	await page.goto('/');
	await loadDeck(page, fixture('Mathematical_Equations_11_Slides_46_KB_3c22e70f4d.pptx'));
	const status = page
		.locator('pptx-ui-status-bar')
		.getByRole('button', { name: /^Accessibility:/u });
	await expect(status).toHaveText('Accessibility: Good to go');
});
