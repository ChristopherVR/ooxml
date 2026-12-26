/**
 * View > Ruler in a document that mixes portrait and landscape sections: the ruler lies over the
 * page that holds the caret, with that section's margins, whether or not the page fits the canvas.
 */
import { expect, test, type Locator, type Page } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { setLook } from './cards-look';
import { newDocument } from './helpers';

const word = (page: Page) => page.locator('docx-editor');

/** Left edge for a poll: NaN while a repaint has the element off the page, so the poll tries again. */
const leftOf = async (target: Locator) => (await target.boundingBox())?.x ?? Number.NaN;

/** Page widths and margins of the fixture's sections at 100%, in CSS pixels. */
const SECTIONS = {
	portrait: { width: 816, left: 96, right: 96 },
	landscape: { width: 1056, left: 192, right: 48 },
	closing: { width: 816, left: 48, right: 144 },
} as const;
type Section = keyof typeof SECTIONS;

/** A portrait, a landscape and another portrait section, one paragraph each, with the ruler on. */
async function open(page: Page, order: readonly Section[] = ['portrait', 'landscape', 'closing']) {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await word(page).evaluate(
		(element, { order, sizes }) => {
			const host = element as DocxEditorElement;
			host.documentModel = {
				...host.documentModel!,
				blocks: order.map((id) => ({
					type: 'paragraph',
					id,
					runs: [{ text: `The ${id} page` }],
				})),
				sections: order.map((id) => ({
					type: 'nextPage',
					endsAtBlockId: id,
					orientation: id === 'landscape' ? 'landscape' : 'portrait',
					pageWidthTwips: sizes[id].width * 15,
					pageHeightTwips: id === 'landscape' ? 12240 : 15840,
					marginTopTwips: 1440,
					marginBottomTwips: 1440,
					marginLeftTwips: sizes[id].left * 15,
					marginRightTwips: sizes[id].right * 15,
					columns: { count: 1, equalWidth: true },
				})),
			} as unknown as NonNullable<DocxEditorElement['documentModel']>;
		},
		{ order, sizes: SECTIONS },
	);
	await word(page).getByRole('tab', { name: 'View', exact: true }).click();
	await word(page).getByRole('button', { name: 'Print Layout', exact: true }).click();
	const ruler = word(page).getByRole('button', { name: 'Ruler', exact: true });
	if ((await ruler.getAttribute('aria-pressed')) !== 'true') await ruler.click();
	await expect(word(page).locator('.dve-ruler')).toBeVisible();
}

async function setZoom(page: Page, percent: number) {
	await word(page).evaluate((element, value) => {
		(element as DocxEditorElement).setZoom(value);
	}, percent);
}

const sheetOf = (page: Page, section: string) =>
	word(page)
		.locator('.dve-print-page')
		.filter({ has: page.locator(`.dve-print-line[data-block-id="${section}"]`) });

/** Puts the caret in `section`'s paragraph by clicking its text. */
async function caretIn(page: Page, section: Section) {
	const line = word(page).locator(`.dve-print-line[data-block-id="${section}"]`);
	await line.scrollIntoViewIfNeeded();
	const text = line.locator('[data-source-start]').first();
	await text.click({ position: { x: 4, y: 6 } });
}

/** How far the ruler's edges and margin bands are from the page and its text column, in pixels. */
const misfit = (page: Page, section: Section) =>
	word(page).evaluate((element, id) => {
		const root = element.shadowRoot!;
		const box = (target: Element) => target.getBoundingClientRect();
		const sheet = root
			.querySelector(`.dve-print-line[data-block-id="${id}"]`)!
			.closest('.dve-print-page')!;
		const column = box(sheet.querySelector('.dve-print-column')!);
		const ruler = root.querySelector('.dve-ruler')!;
		const band = (side: string) => box(ruler.shadowRoot!.querySelector(`[data-margin="${side}"]`)!);
		const marker = box(ruler.shadowRoot!.querySelector('[data-marker="left"]')!);
		const off = [
			box(ruler).left - box(sheet).left,
			box(ruler).right - box(sheet).right,
			band('start').right - column.left,
			band('end').left - column.right,
			(marker.left + marker.right) / 2 - column.left,
		];
		return Math.max(...off.map(Math.abs));
	}, section);

const aligned = (page: Page, section: Section) =>
	expect
		.poll(() => misfit(page, section), { message: `ruler over the ${section} page` })
		.toBeLessThan(1);

/** The page's left edge can be scrolled to: at the far left it is not cut off by the canvas. */
const cutOff = (page: Page, section: Section) =>
	word(page).evaluate((element, id) => {
		const root = element.shadowRoot!;
		const canvas = root.querySelector('.dve-canvas')!;
		canvas.scrollLeft = 0;
		const sheet = root
			.querySelector(`.dve-print-line[data-block-id="${id}"]`)!
			.closest('.dve-print-page')!;
		return canvas.getBoundingClientRect().left - sheet.getBoundingClientRect().left;
	}, section);

for (const [name, width] of [
	['narrower than', 1500],
	['wider than', 900],
] as const)
	for (const look of [null, 'cards'] as const)
		test(`the ruler follows the caret's section, pages ${name} the canvas${look ? ', cards look' : ''}`, async ({
			page,
		}) => {
			await page.setViewportSize({ width, height: 900 });
			await open(page);
			if (look) await setLook(page, 'light', look);
			const canvas = word(page).locator('.dve-canvas');
			for (const zoom of [100, 60, 150]) {
				await setZoom(page, zoom);
				await expect
					.poll(async () => (await sheetOf(page, 'landscape').boundingBox())?.width ?? Number.NaN)
					.toBeCloseTo((SECTIONS.landscape.width * zoom) / 100, 0);
				for (const section of ['landscape', 'portrait', 'closing'] as const) {
					await caretIn(page, section);
					await aligned(page, section);
					expect(await cutOff(page, section)).toBeLessThanOrEqual(0);
					await aligned(page, section);
					await canvas.evaluate((el) => (el.scrollLeft = 120));
					await aligned(page, section);
				}
			}
		});

test('the ruler follows the caret among pages set side by side', async ({ page }) => {
	await page.setViewportSize({ width: 1500, height: 900 });
	await open(page);
	await word(page).getByRole('button', { name: 'Multiple pages' }).click();
	await expect(word(page).locator('.dve-canvas')).toHaveAttribute('data-multipage', '');
	for (const section of ['landscape', 'closing', 'portrait'] as const) {
		await caretIn(page, section);
		await aligned(page, section);
	}
});

test('the ruler stays over the page when the canvas changes width', async ({ page }) => {
	await page.setViewportSize({ width: 1700, height: 900 });
	await open(page);
	await setZoom(page, 100);
	await caretIn(page, 'landscape');
	await aligned(page, 'landscape');
	for (const width of [1100, 760, 1500]) {
		await page.setViewportSize({ width, height: 900 });
		await aligned(page, 'landscape');
	}
	await word(page).getByRole('button', { name: 'Comments', exact: true }).first().click();
	await expect(word(page).locator('office-ui-comments-pane')).toBeVisible();
	await aligned(page, 'landscape');
	await setLook(page, 'light', 'cards');
	await aligned(page, 'landscape');
});

test('the ruler stays over the page whose header is edited', async ({ page }) => {
	await page.setViewportSize({ width: 900, height: 900 });
	await open(page);
	await setZoom(page, 60);
	await caretIn(page, 'landscape');
	await sheetOf(page, 'landscape').dblclick({ position: { x: 200, y: 20 } });
	await expect(word(page).getByRole('tab', { name: 'Header & Footer', exact: true })).toBeVisible();
	await page.keyboard.type('Heading of the page');
	await aligned(page, 'landscape');
});

test('an indent dragged on a landscape page counts from its own margin', async ({ page }) => {
	await page.setViewportSize({ width: 900, height: 900 });
	await open(page);
	await setZoom(page, 100);
	await caretIn(page, 'landscape');
	await aligned(page, 'landscape');
	const marker = word(page).locator('.dve-ruler [data-marker="left"]');
	const box = (await marker.boundingBox())!;
	const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(x + 96, y, { steps: 4 });
	await page.mouse.up();
	const line = word(page).locator('.dve-print-line[data-block-id="landscape"]');
	const column = sheetOf(page, 'landscape').locator('.dve-print-column');
	await expect
		.poll(async () => {
			const text = await leftOf(line.locator('[data-source-start]').first());
			return Math.round(text - (await leftOf(column)));
		})
		.toBe(96);
	await expect.poll(async () => Math.round((await leftOf(marker)) - box.x)).toBe(96);
});

for (const view of ['Draft', 'Web Layout'] as const)
	test(`${view} keeps the ruler over its one sheet`, async ({ page }) => {
		await page.setViewportSize({ width: 900, height: 900 });
		await open(page, ['portrait', 'landscape']);
		await word(page).getByRole('button', { name: view, exact: true }).click();
		await setZoom(page, 100);
		await expect
			.poll(() =>
				word(page).evaluate((element) => {
					const root = element.shadowRoot!;
					const ruler = root.querySelector('.dve-ruler')!;
					const [scale, sheet, text] = [
						ruler,
						root.querySelector('.dve-paper')!,
						root.querySelector('.dve-paper .ProseMirror')!,
					].map((target) => target.getBoundingClientRect());
					const start = ruler.shadowRoot!.querySelector('[data-margin="start"]')!;
					const top = root.querySelector('.dve-canvas')!.getBoundingClientRect().top;
					const off = [
						scale!.left - sheet!.left,
						scale!.right - sheet!.right,
						start.getBoundingClientRect().right - text!.left,
						Math.min(0, scale!.top - top),
					];
					return Math.max(...off.map(Math.abs));
				}),
			)
			.toBeLessThan(1);
	});

test('a wider page moves no other page when printing, and the ruler is not printed', async ({
	page,
}) => {
	await page.setViewportSize({ width: SECTIONS.portrait.width, height: 900 });
	await open(page);
	await page.emulateMedia({ media: 'print' });
	await expect(word(page).locator('.dve-ruler')).toBeHidden();
	const [first, last] = [sheetOf(page, 'portrait'), sheetOf(page, 'closing')];
	expect((await first.boundingBox())!.x).toBeCloseTo(0, 0);
	expect((await last.boundingBox())!.x).toBeCloseTo(0, 0);
});
