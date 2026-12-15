import { writeFile } from 'node:fs/promises';

/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright API */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { savePptxViaBackstage } from './save-pptx';
import {
	fixture,
	loadDeck,
	ribbonTab,
	selectElement,
	settledBox,
	slideElements,
	slideStage,
} from './support/deck';
import { downloadBytes } from './support/exports';

test.use({ viewport: { width: 1440, height: 900 } });

const GROUPS = [
	'insert.slides',
	'insert.tables',
	'insert.images',
	'insert.camera',
	'insert.illustrations',
	'insert.forms',
	'insert.addIns',
	'insert.links',
	'insert.comments',
	'insert.text',
	'insert.symbols',
	'insert.media',
];
const CONTROLS = [
	'insert.slides.newSlide',
	'insert.slides.reuseSlides',
	'insert.tables.table',
	'insert.images.pictures',
	'insert.images.screenshot',
	'insert.images.photoAlbum',
	'insert.camera.cameo',
	'insert.illustrations.shapes',
	'insert.illustrations.icons',
	'insert.illustrations.threeDModels',
	'insert.illustrations.smartArt',
	'insert.illustrations.chart',
	'insert.forms.forms',
	'insert.addIns.getAddIns',
	'insert.addIns.myAddIns',
	'insert.links.zoom',
	'insert.links.link',
	'insert.links.action',
	'insert.comments.comment',
	'insert.text.textBox',
	'insert.text.headerFooter',
	'insert.text.wordArt',
	'insert.text.dateTime',
	'insert.text.slideNumber',
	'insert.text.object',
	'insert.symbols.equation',
	'insert.symbols.symbol',
	'insert.media.media',
	'insert.media.audio',
	'insert.media.screenRecording',
];

async function openInsert(page: Page, customization?: unknown) {
	await loadDeck(
		page,
		undefined,
		customization ? `/?customization=${encodeURIComponent(JSON.stringify(customization))}` : '/',
	);
	await ribbonTab(page, 'Insert').click();
	return page.locator('pptx-ui-ribbon-insert');
}

test('shared Insert ribbon exposes every canonical group and control id once', async ({
	page,
}, info) => {
	const insert = await openInsert(page);
	await page.screenshot({ path: info.outputPath('insert.png') });
	for (const id of GROUPS) {
		await expect(insert.locator(`[data-ribbon-group="${id}"]`)).toHaveCount(1);
	}
	for (const id of CONTROLS) {
		await expect(insert.locator(`[data-ribbon-control="${id}"]`)).toHaveCount(1);
	}
	await expect(insert.getByRole('button', { name: 'Shapes', exact: true })).toBeVisible();
	await expect(insert.getByRole('button', { name: 'Chart', exact: true })).toBeVisible();
});

test('Text Box, Shape and Table insert into the deck, undo and survive save and reload', async ({
	page,
}, info) => {
	const insert = await openInsert(page);
	const before = await slideElements(page).count();
	// Keyboard activation, not only pointer.
	await insert.getByRole('button', { name: 'Text Box', exact: true }).focus();
	await page.keyboard.press('Enter');
	await expect(slideElements(page)).toHaveCount(before + 1);
	await insert.getByRole('button', { name: 'Shapes', exact: true }).click();
	await insert
		.locator('[data-ribbon-control="insert.illustrations.shapes"] [data-insert-item="star5"]')
		.click();
	await expect(slideElements(page)).toHaveCount(before + 2);
	await insert.getByRole('button', { name: 'Table', exact: true }).click();
	await insert.getByRole('menuitem', { name: 'Insert Table...', exact: true }).click();
	await expect(slideElements(page)).toHaveCount(before + 3);
	await page.keyboard.press('Control+z');
	await expect(slideElements(page)).toHaveCount(before + 2);
	await page.keyboard.press('Control+y');
	await expect(slideElements(page)).toHaveCount(before + 3);
	const saved = info.outputPath('insert-edit.pptx');
	await writeFile(saved, await downloadBytes(await savePptxViaBackstage(page)));
	await loadDeck(page, saved);
	await expect(slideElements(page)).toHaveCount(before + 3);
});

test('clicking Text Box focuses the new empty box for typing', async ({ page }) => {
	const insert = await openInsert(page);
	const before = await slideElements(page).count();
	await insert.getByRole('button', { name: 'Text Box', exact: true }).click();
	const editor = page.locator('[data-inline-editor]');
	await expect(slideElements(page)).toHaveCount(before + 1);
	await expect(editor).toBeFocused();
	await expect(editor).toBeEmpty();
	await page.keyboard.press('H');
	await expect(editor).toHaveText('H');
	const caret = await editor.evaluate((element) => {
		const selection = element.ownerDocument.getSelection();
		const focus = selection?.focusNode;
		if (!selection?.isCollapsed || !focus || !element.contains(focus)) return null;
		const preceding = element.ownerDocument.createRange();
		preceding.selectNodeContents(element);
		preceding.setEnd(focus, selection.focusOffset);
		return preceding.toString().length;
	});
	expect(caret).toBe(1);
	await page.keyboard.type('ello');
	await expect(editor).toHaveText('Hello');

	await page
		.locator('[data-pptx-viewport]')
		.first()
		.click({ position: { x: 4, y: 4 } });
	await expect(editor).toHaveCount(0);
	await expect(slideElements(page).getByText('Hello', { exact: true })).toHaveCount(1);
});

test('Draw Text Box previews and cancels, then edits and saves the dragged bounds', async ({
	page,
}, info) => {
	const insert = await openInsert(page);
	const before = await slideElements(page).count();
	const arm = async () => {
		await insert.locator('[data-ribbon-control="insert.text.textBox"] .trigger').click();
		await insert.getByRole('menuitem', { name: 'Draw Text Box', exact: true }).click();
	};
	await arm();
	const layer = page.locator('[data-pptx-draw-text-box]');
	await expect(layer).toBeVisible();
	const stage = await settledBox(slideStage(page), 'expected a visible slide');
	const start = { x: stage.x + stage.width * 0.62, y: stage.y + stage.height * 0.64 };
	const end = { x: stage.x + stage.width * 0.24, y: stage.y + stage.height * 0.47 };
	async function drag() {
		await page.mouse.move(start.x, start.y);
		await page.mouse.down();
		await page.mouse.move(end.x, end.y, { steps: 8 });
	}
	await drag();
	await expect(layer.locator('div')).toBeVisible();
	await page.screenshot({ path: info.outputPath('drawing-text-box.png') });
	await page.keyboard.press('Escape');
	await page.mouse.up();
	await expect(layer).toHaveCount(0);
	await expect(slideElements(page)).toHaveCount(before);
	await arm();
	await drag();
	await page.mouse.up();
	await expect(layer).toHaveCount(0);
	const editor = page.locator('[data-inline-editor]');
	await expect(editor).toBeFocused();
	await expect(editor).toBeEmpty();
	await page.keyboard.type('A drawn box');
	await page
		.locator('[data-pptx-viewport]')
		.first()
		.click({ position: { x: 4, y: 4 } });
	await expect(editor).toHaveCount(0);
	const checkBox = async () => {
		await expect(slideElements(page)).toHaveCount(before + 1);
		const element = slideElements(page).filter({ hasText: 'A drawn box' });
		await expect(element).toHaveCount(1);
		const canvas = await settledBox(slideStage(page), 'missing slide');
		const box = await settledBox(element, 'missing text box');
		expect((box.x - canvas.x) / canvas.width).toBeCloseTo(0.24, 2);
		expect((box.y - canvas.y) / canvas.height).toBeCloseTo(0.47, 2);
		expect(box.width / canvas.width).toBeCloseTo(0.38, 2);
		expect(box.height / canvas.height).toBeCloseTo(0.17, 2);
	};
	await checkBox();
	const saved = info.outputPath('draw-text.pptx');
	await writeFile(saved, await downloadBytes(await savePptxViaBackstage(page)));
	await loadDeck(page, saved);
	await checkBox();
});

test('Chart, Action and Field menus insert native elements and dismiss from the keyboard', async ({
	page,
}) => {
	const insert = await openInsert(page);
	const before = await slideElements(page).count();
	await insert.getByRole('button', { name: 'Chart', exact: true }).click();
	await insert
		.locator('[data-ribbon-control="insert.illustrations.chart"] [data-insert-item="pie"]')
		.click();
	await expect(slideElements(page)).toHaveCount(before + 1);

	const action = insert.getByRole('button', { name: 'Action', exact: true });
	await action.focus();
	await page.keyboard.press('ArrowDown');
	await expect(action).toHaveAttribute('aria-expanded', 'true');
	await expect(insert.getByRole('menuitem').first()).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(action).toHaveAttribute('aria-expanded', 'false');
	await expect(action).toBeFocused();
	await action.click();
	await insert.getByRole('menuitem').first().click();
	await expect(slideElements(page)).toHaveCount(before + 2);

	await insert.getByRole('button', { name: 'Slide Number', exact: true }).click();
	await expect(slideElements(page)).toHaveCount(before + 3);
	const table = insert.getByRole('button', { name: 'Table', exact: true });
	await table.click();
	await page.mouse.click(5, 5);
	await expect(table).toHaveAttribute('aria-expanded', 'false');
});

test('Freeform tools keep pressed state, and Link follows the selection', async ({ page }) => {
	const insert = await openInsert(page);
	const curve = insert.getByRole('button', { name: 'Curve', exact: true });
	await expect(curve).toHaveAttribute('aria-pressed', 'false');
	await curve.click();
	await expect(curve).toHaveAttribute('aria-pressed', 'true');
	await curve.click();
	await expect(curve).toHaveAttribute('aria-pressed', 'false');
	const link = insert.getByRole('button', { name: 'Link', exact: true });
	await expect(link).toBeDisabled();
	await selectElement(page, slideElements(page).first());
	await expect(link).toBeEnabled();
});

test('native dialogs and pickers stay with the host', async ({ page }) => {
	const insert = await openInsert(page);
	const before = await slideElements(page).count();
	await insert.getByRole('button', { name: 'SmartArt', exact: true }).click();
	const smartArt = page.getByRole('dialog', { name: /Insert SmartArt/iu });
	await expect(smartArt).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(smartArt).toBeHidden();
	await insert.getByRole('button', { name: 'Equation', exact: true }).click();
	await expect(page.getByRole('dialog', { name: /^Insert Equation$/iu })).toBeVisible();
	await page.keyboard.press('Escape');
	const chooser = page.waitForEvent('filechooser');
	await insert.getByRole('button', { name: 'Pictures', exact: true }).click();
	await insert.getByRole('menuitem', { name: 'This Device...', exact: true }).click();
	await (await chooser).setFiles(fixture('test-image.gif'));
	await expect(slideElements(page)).toHaveCount(before + 1);
});

test('Insert groups and controls retain public customization IDs', async ({ page }) => {
	const customization = {
		ribbon: {
			hiddenButtons: ['insert.illustrations.chart', 'insert.links.action', 'insert.text.dateTime'],
			hiddenGroups: ['insert.media'],
		},
	};
	await openInsert(page, customization);
	for (const id of customization.ribbon.hiddenButtons) {
		await expect(page.locator(`[data-ribbon-control="${id}"]`)).toBeHidden();
	}
	await expect(page.locator('[data-ribbon-group="insert.media"]')).toBeHidden();
	await expect(page.locator('[data-ribbon-control="insert.tables.table"]')).toBeVisible();
});

test.describe('touch Insert controls', () => {
	test.use({ hasTouch: true });
	test('targets, theme tokens, focus and forced colors remain usable', async ({ page }) => {
		await loadDeck(page);
		await ribbonTab(page, 'Insert').tap();
		const insert = page.locator('pptx-ui-ribbon-insert');
		await insert.evaluate((host) => host.style.setProperty('--pptx-primary', '#123456'));
		await page.setViewportSize({ width: 900, height: 900 });
		// The ribbon collapses its groups a frame or more after the resize: wait until the set
		// of collapsed groups stops changing, or a group can collapse after it was checked.
		const collapsedGroups = insert.locator('[data-ribbon-group][data-collapsed]');
		let lastCollapsed = -1;
		await expect
			.poll(
				async () => {
					const count = await collapsedGroups.count();
					const settled = count > 0 && count === lastCollapsed;
					lastCollapsed = count;
					return settled;
				},
				{ intervals: [100] },
			)
			.toBe(true);
		// At 900px several groups collapse into popups: open the one holding the control.
		const reveal = async (group: string) => {
			const collapsed = insert.locator(`[data-ribbon-group="${group}"][data-collapsed]`);
			if ((await collapsed.count()) > 0) {
				await collapsed.locator('.face').tap();
			}
		};
		await reveal('insert.tables');
		const table = insert.getByRole('button', { name: 'Table', exact: true });
		expect((await table.boundingBox())!.height).toBeGreaterThanOrEqual(44);
		await table.focus();
		await expect(table).toBeFocused();
		await reveal('insert.illustrations');
		const shape = insert.getByRole('button', { name: 'Shapes', exact: true });
		expect((await shape.boundingBox())!.height).toBeGreaterThanOrEqual(44);
		await reveal('insert.images');
		const pictures = insert.getByRole('button', { name: 'Pictures', exact: true });
		await pictures.tap();
		const item = insert.getByRole('menuitem', { name: 'This Device...', exact: true });
		expect((await item.boundingBox())!.height).toBeGreaterThanOrEqual(44);
		await page.emulateMedia({ forcedColors: 'active' });
		await expect(item).toBeVisible();
		await page.keyboard.press('Escape');
		await expect(pictures).toBeFocused();
	});
});
