/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The quick-access row's "More actions" (...) menu follows the host's switches in every binding
 * (issues #1134 and #1135). The decision is one shared function
 * (`isOverflowMenuEntryAvailable` in `ooxml-ui/pptx`), but each binding keeps its own table of
 * rows and has to consult it: a binding that forgets shows Protect Presentation on a deck the host
 * made read-only, or Copy Slide as Image with copying switched off, and its unit suite stays green.
 *
 * The demos read `?customization=<json>` (`demos/pptx/shared/demo-customization.ts`), so the same
 * steps run unchanged against all five demos.
 *
 * Run: PPTX_E2E_PORT_OFFSET=600 bunx playwright test overflow-menu-gates --project=react
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { loadDeck, SAMPLE_DECK } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

function withCustomization(customization: object): string {
	return `/?customization=${encodeURIComponent(JSON.stringify(customization))}`;
}

/** Open the More actions menu and wait until it lists Document Properties, which is always offered. */
async function openMoreActions(page: Page): Promise<void> {
	const trigger = page.getByRole('button', { name: 'More actions', exact: true }).first();
	await trigger.click();
	await expect.poll(() => visibleMenuRows(page)).toContain('Document Properties');
}

/**
 * The labels of the visible menu rows. Bindings draw them as `button` or `menuitem`, with an icon
 * before the text, so the row's whole text is its label.
 */
function visibleMenuRows(page: Page): Promise<string[]> {
	return page.evaluate(() =>
		[...document.querySelectorAll('button, [role="menuitem"]')]
			.filter((node) => {
				const box = node.getBoundingClientRect();
				return box.width > 0 && box.height > 0 && getComputedStyle(node).visibility !== 'hidden';
			})
			.map((node) => (node.textContent ?? '').replace(/\s+/gu, ' ').trim()),
	);
}

test.describe('More actions menu gates', () => {
	test('an editable deck offers Protect Presentation and Copy Slide as Image', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK);
		await openMoreActions(page);
		const rows = await visibleMenuRows(page);
		expect(rows).toContain('Protect Presentation');
		expect(rows).toContain('Copy Slide as Image');
	});

	test('a read-only deck leaves out Protect Presentation but keeps Document Properties', async ({
		page,
	}) => {
		await loadDeck(page, SAMPLE_DECK, withCustomization({ capabilities: { edit: false } }));
		await openMoreActions(page);
		const rows = await visibleMenuRows(page);
		expect(rows).not.toContain('Protect Presentation');
		expect(rows).toContain('Document Properties');
	});

	test('copying switched off removes Copy Slide as Image and keeps Print', async ({ page }) => {
		await loadDeck(page, SAMPLE_DECK, withCustomization({ capabilities: { copy: false } }));
		await openMoreActions(page);
		const rows = await visibleMenuRows(page);
		expect(rows).not.toContain('Copy Slide as Image');
		expect(rows).toContain('Print');
	});
});
