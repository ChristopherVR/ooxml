/**
 * Contrast themes (forced colours): no button or tab may hide its own label. The browser paints a
 * background of its own (Canvas) behind text unless the element opts out with
 * `forced-color-adjust: none`, so a label in HighlightText on an accent fill was invisible in the
 * themes that give HighlightText and Canvas the same colour.
 */
import type { Page } from '@playwright/test';
import { expect, openSurface, PRODUCTS, test } from './support/suite';

test.use({ viewport: { width: 1440, height: 900 } });

/** Labels of visible, enabled buttons and tabs whose text has the colour of what is behind it. */
const hiddenLabels = (page: Page) =>
	page.evaluate(() => {
		const probe = document.body.appendChild(document.createElement('i'));
		probe.style.cssText = 'color:Canvas;forced-color-adjust:none';
		const canvas = getComputedStyle(probe).color;
		probe.remove();
		const transparent = (color: string) => /^transparent$|[,/]\s*0(?:\.0+)?\)$/u.test(color);
		const parent = (element: Element): Element | null =>
			element.assignedSlot ??
			element.parentElement ??
			(element.getRootNode() as ShadowRoot).host ??
			null;
		const behind = (element: Element): string => {
			for (let at: Element | null = element; at; at = parent(at)) {
				const color = getComputedStyle(at).backgroundColor;
				if (!transparent(color)) return color;
			}
			return canvas;
		};
		const hidden: string[] = [];
		let checked = 0;
		const visit = (root: Document | ShadowRoot | Element, inControl: boolean): void => {
			for (const element of root.children) {
				const control =
					inControl || element.matches('button:enabled, [role="button"], [role="tab"], a[href]');
				const text = [...element.childNodes]
					.filter((node) => node.nodeType === Node.TEXT_NODE)
					.map((node) => node.textContent?.trim() ?? '')
					.join('');
				if (control && text && element.checkVisibility({ checkVisibilityCSS: true })) {
					const style = getComputedStyle(element);
					const plate = style.getPropertyValue('forced-color-adjust') !== 'none';
					checked += 1;
					if (style.color === (plate ? canvas : behind(element)))
						hidden.push(`${element.localName}.${element.className}: ${text}`);
				}
				if (element.shadowRoot) visit(element.shadowRoot, control);
				visit(element, control);
			}
		};
		visit(document, false);
		return { checked, hidden };
	});

/** The colour of the keyboard focus ring on the focused control, and of what it is drawn on. */
const focusRing = (page: Page) =>
	page.evaluate(() => {
		let at = document.activeElement!;
		while (at.shadowRoot?.activeElement) at = at.shadowRoot.activeElement;
		const style = getComputedStyle(at);
		let behind: Element | null = at;
		while (behind && /^transparent$|[,/]\s*0\)$/u.test(getComputedStyle(behind).backgroundColor))
			behind = behind.parentElement;
		return {
			drawn: style.outlineStyle !== 'none' && Number.parseFloat(style.outlineWidth) > 0,
			ring: style.outlineColor,
			fill: behind && getComputedStyle(behind).backgroundColor,
		};
	});

const FILE_TAB = {
	docx: 'docx-editor .dve-ribbon .file',
	xlsx: 'xlsx-editor office-ui-ribbon .file',
	vsdx: 'visio-viewer office-ui-ribbon .file',
} as const;

for (const colorScheme of ['light', 'dark'] as const) {
	test.describe(`contrast theme, ${colorScheme}`, () => {
		test.beforeEach(async ({ page }) => {
			await page.emulateMedia({ forcedColors: 'active', colorScheme });
		});

		for (const surface of [...PRODUCTS, 'files', 'settings', 'teams'] as const) {
			test(`${surface} shows the text of every button and tab`, async ({ page }) => {
				await openSurface(page, surface);
				const labels = await hiddenLabels(page);
				expect(labels.checked).toBeGreaterThan(5);
				expect(labels.hidden).toEqual([]);
			});
		}

		for (const product of ['docx', 'xlsx', 'vsdx'] as const) {
			test(`${product} shows the focus ring of the File tab and the File view`, async ({
				page,
			}) => {
				await openSurface(page, product);
				await page.keyboard.press('Tab');
				await page.locator(FILE_TAB[product]).first().focus();
				const tab = await focusRing(page);
				expect(tab.drawn).toBe(true);
				expect(tab.ring).not.toBe(tab.fill);
				await page.keyboard.press('Enter');
				const items = page.locator('office-ui-backstage[open] nav .item:enabled:visible');
				await expect(items.first()).toBeVisible();
				for (const item of [
					items.first(),
					page.locator('office-ui-backstage[open] nav .item[aria-current="page"]'),
				]) {
					await item.focus();
					const ring = await focusRing(page);
					expect(ring.drawn).toBe(true);
					expect(ring.ring).not.toBe(ring.fill);
				}
				expect((await hiddenLabels(page)).hidden).toEqual([]);
			});
		}

		test('the main button of a Word dialog shows its text', async ({ page }) => {
			await openSurface(page, 'docx');
			await page.locator('docx-editor .ProseMirror p').first().click();
			await page.keyboard.press('Control+k');
			const main = page.locator('docx-editor .dve-dialog-primary:visible').first();
			await expect(main).toBeVisible();
			await expect(main).toHaveCSS('forced-color-adjust', 'none');
			expect((await hiddenLabels(page)).hidden).toEqual([]);
		});
	});
}
