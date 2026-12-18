import { expect, test, type Page } from '@playwright/test';
import { openSample } from './helpers';

/** The controls of the Home tab: pairs that overlap, and ones that stick out of their group. */
const faults = (page: Page) =>
	page.locator('docx-editor').evaluate((element) => {
		const panel = element.shadowRoot!.querySelector('.ribbon-panel[data-panel="Home"]')!;
		const controls = [...panel.querySelectorAll<HTMLElement>('button, select, .ribbon-combo')]
			.filter((item) => !item.parentElement!.closest('.ribbon-combo') && item.checkVisibility())
			// The style tiles scroll inside their strip, which clips them.
			.filter((item) => !item.matches('.style-tile'))
			.map((item) => ({
				name: `${item.getAttribute('aria-label') ?? item.textContent} (${item.className})`,
				group: item.closest('.ribbon-group')!,
				box: item.getBoundingClientRect(),
			}))
			.filter(({ box }) => box.width > 0 && box.height > 0);
		const found: string[] = [];
		controls.forEach((a, index) => {
			if (a.box.right > a.group.getBoundingClientRect().right + 0.5)
				found.push(`${a.name} sticks out`);
			for (const b of controls.slice(index + 1)) {
				const width = Math.min(a.box.right, b.box.right) - Math.max(a.box.left, b.box.left);
				const height = Math.min(a.box.bottom, b.box.bottom) - Math.max(a.box.top, b.box.top);
				if (width > 0.5 && height > 0.5) found.push(`${a.name} / ${b.name}`);
			}
		});
		return found;
	});

const foldedGroups = (page: Page) =>
	page
		.locator('docx-editor')
		.evaluate((element) =>
			[
				...element.shadowRoot!.querySelectorAll<HTMLElement>(
					'.ribbon-panel[data-panel="Home"] .ribbon-group[data-collapsed]',
				),
			].map((group) => group.dataset.label),
		);

async function addStyle(page: Page, css: string) {
	await page.locator('docx-editor').evaluate((element, text) => {
		const style = document.createElement('style');
		style.textContent = text;
		element.shadowRoot!.append(style);
	}, css);
	const { width, height } = page.viewportSize()!;
	await page.setViewportSize({ width: width - 1, height });
	await page.setViewportSize({ width, height });
}

// CI's interface font is about a tenth wider than Windows'.
const WIDER = '.dve-ribbon * { letter-spacing: 0.06em !important; }';

for (const width of [1024, 1100, 1280, 1366, 1440, 1920])
	for (const wider of [false, true])
		test(`no Home command covers another at ${width} px${wider ? ', with wider text' : ''}`, async ({
			page,
		}) => {
			await page.setViewportSize({ width, height: 800 });
			await openSample(page);
			if (wider) await addStyle(page, WIDER);
			await expect.poll(() => faults(page)).toEqual([]);
		});

test('Phonetic Guide and Text Effects fold no group that fits without them', async ({ page }) => {
	await page.setViewportSize({ width: 1440, height: 800 });
	await openSample(page);
	const folded = await foldedGroups(page);
	await addStyle(
		page,
		'[data-label="Font"] :is([aria-label="Phonetic guide"], [aria-label="Text effects and typography"]) { display: none !important; }',
	);
	expect(await foldedGroups(page)).toEqual(folded);
});
