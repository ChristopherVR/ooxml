/**
 * The inspector's Format pane sections (`pptx-ui-format-section`), found by
 * their framework-neutral `data-pptx-format-section` id.
 */
import { expect } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { inspector } from './deck';

/** One Format pane section of the visible inspector (`fill`, `sizePosition`, ...). */
export function formatSection(page: Page, id: string): Locator {
	return inspector(page).locator(`[data-pptx-format-section="${id}"]`).first();
}

/**
 * Expand a Format pane section when it is closed, so a spec can reach the
 * controls inside it (sections other than the selection's first ones start
 * closed).
 */
export async function openFormatSection(page: Page, id: string): Promise<Locator> {
	const section = formatSection(page, id);
	await section.waitFor();
	if ((await section.getAttribute('open')) === null) {
		// Not a `summary` inside the section, such as the text warp gallery's.
		await section.locator('summary[part="heading"]').click();
	}
	await expect(section).toHaveAttribute('open', '');
	return section;
}

/** The picker settles on `hex`: the one `change` a drag ends with. */
export async function settleColor(input: Locator, hex: string): Promise<void> {
	await input.evaluate((element, value) => {
		const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
		setter?.call(element, value);
		element.dispatchEvent(new Event('input', { bubbles: true }));
		element.dispatchEvent(new Event('change', { bubbles: true }));
	}, hex);
}
