import type { Locator, Page } from '@playwright/test';

/** Helpers of the cards look specs of the Word, Excel and Visio editors. */

/** Set the page's look and mode, as a host does on its root element. */
export async function setLook(
	page: Page,
	theme: 'light' | 'dark',
	look: 'cards' | null,
): Promise<void> {
	await page.evaluate(
		([mode, value]) => {
			const root = document.documentElement;
			root.setAttribute('data-office-theme', mode!);
			if (value) root.setAttribute('data-office-look', value);
			else root.removeAttribute('data-office-look');
		},
		[theme, look] as const,
	);
	// Two frames: observers of the canvas size have run and painted.
	await page.evaluate(
		() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
	);
}

export const style = (target: Locator, property: string): Promise<string> =>
	target.first().evaluate((el, name) => getComputedStyle(el).getPropertyValue(name), property);

/** Box and paint styles of each visible part of the chrome that `selectors` name. */
export async function chromeStyles(
	editor: Locator,
	selectors: readonly string[],
): Promise<Record<string, Record<string, string>>> {
	const result: Record<string, Record<string, string>> = {};
	for (const selector of selectors) {
		const part = editor.locator(selector).first();
		if (!(await part.isVisible())) continue;
		result[selector] = await part.evaluate((el) => {
			const computed = getComputedStyle(el);
			const names = ['background-color', 'border', 'border-radius', 'box-shadow', 'outline'];
			names.push('margin', 'padding', 'gap', 'width', 'height', 'overflow');
			return Object.fromEntries(names.map((name) => [name, computed.getPropertyValue(name)]));
		});
	}
	return result;
}
