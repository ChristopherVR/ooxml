/**
 * Ribbon groups fold into one button when the window is too narrow for them, as in Office
 * (`ribbon-overflow.ts`). A spec that runs at a narrow width and needs a control inside a
 * folded group opens that group first, as a user would.
 */
import type { Locator } from '@playwright/test';

/**
 * Open the folded ribbon group that holds `control`, if it is folded and closed. A control in
 * a group that is not folded is left alone.
 */
export async function revealRibbonControl(control: Locator): Promise<void> {
	const group = await control.first().evaluate((el) => {
		let node: Node | null = el;
		let owner: Element | null = null;
		while (node) {
			if (node instanceof Element && node.matches('[data-ribbon-group][data-collapsed]')) {
				owner = node;
			}
			node = node instanceof ShadowRoot ? node.host : node.parentNode;
		}
		return owner && !owner.hasAttribute('data-open')
			? owner.getAttribute('data-ribbon-group')
			: null;
	});
	if (!group) {
		return;
	}
	const page = control.page();
	const owner = page.locator(`[data-ribbon-group="${group}"][data-collapsed]`).first();
	await owner.locator(':scope > [data-pptx-chrome="ribbon-collapse"], button.face').first().click();
}
