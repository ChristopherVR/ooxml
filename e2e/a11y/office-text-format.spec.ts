import { expect, openHome, test } from './support/suite';

test.use({ layout: 'simple' });

type Editor = HTMLElement & {
	select(range: string): void;
	focusGrid(): void;
	getToolbarProps(): {
		selection: unknown;
		bold: boolean;
		fontSize: number;
		fontFamily: string;
		alignment: string;
	};
};

for (const kind of ['docx', 'xlsx']) {
	for (const phone of [false, true]) {
		test.describe(`${kind} text formatting on ${phone ? 'a touch phone' : 'a desktop'}`, () => {
			test.use({
				viewport: phone ? { width: 320, height: 740 } : { width: 1440, height: 900 },
				hasTouch: phone,
			});
			test('the same selection receives the font, size, bold and alignment changes', async ({
				page,
			}) => {
				await openHome(page);
				await page.locator(`#quick-create [data-create="${kind}"]`).click();
				const editor = page.locator(kind + '-editor');
				await expect(editor).toBeVisible({ timeout: 60000 });
				await expect(page.locator('#status')).toHaveText('Ready', { timeout: 60000 });
				if (kind === 'docx') {
					await editor.locator('.ProseMirror').first().click();
					await page.keyboard.type('Friday at three');
					await page.keyboard.press('Control+a');
				} else {
					await editor.evaluate((element) => {
						const sheet = element as Editor;
						sheet.select('A1:B1');
						sheet.focusGrid();
					});
				}
				const state = () =>
					editor.evaluate((element) => {
						const { selection, fontFamily, fontSize, bold, alignment } = (
							element as Editor
						).getToolbarProps();
						return { selection, fontFamily, fontSize, bold, alignment };
					});
				const initial = await state();
				const toolbar = page.locator('#doc-format');
				const toggle = page.getByRole('button', { name: 'Text formatting', exact: true });
				if (phone) await toggle.press('Enter');
				await expect(toolbar).toBeVisible();
				await toolbar.getByRole('button', { name: 'Bold', exact: true }).click();
				await toolbar.getByLabel('Font family').selectOption('Georgia');
				await toolbar.getByLabel('Font size').selectOption('18');
				await toolbar.getByRole('button', { name: 'Center', exact: true }).click();
				const expected = {
					selection: initial.selection,
					fontFamily: 'Georgia',
					fontSize: 18,
					bold: true,
					alignment: 'center',
				};
				await expect.poll(state).toEqual(expected);
				await expect(toolbar.getByRole('button', { name: 'Bold', exact: true })).toHaveAttribute(
					'aria-pressed',
					'true',
				);
				if (phone) {
					await page.keyboard.press('Escape');
					await expect(toolbar).toBeHidden();
					await expect(toggle).toBeFocused();
					await expect(page.locator('#tabs')).toBeHidden();
					await expect(page.getByRole('button', { name: 'Focus on the document' })).toBeInViewport({
						ratio: 0.99,
					});
				}
				const more = page.locator('#actions-more');
				const menu = page.locator('#actions-menu');
				await more.click();
				await expect(menu).toBeVisible();
				const undo = menu.getByRole('menuitem', { name: 'Undo', exact: true });
				const redo = menu.getByRole('menuitem', { name: 'Redo', exact: true });
				if (phone) {
					await expect(redo).toBeDisabled();
					await undo.tap();
				} else {
					await expect(undo).toHaveCount(0);
					await expect(redo).toHaveCount(0);
					await page.keyboard.press('Escape');
					await page.locator('#doc-undo').click();
				}
				await expect.poll(state).toEqual({ ...expected, alignment: initial.alignment });
				if (phone) {
					await more.tap();
					await redo.tap();
				} else await page.locator('#doc-redo').click();
				await expect.poll(state).toEqual(expected);
				await page.locator('#layout-toggle').click();
				await expect(toolbar).toBeHidden();
				await more.click();
				await expect(menu).toBeVisible();
				await expect(undo).toHaveCount(0);
				await expect(redo).toHaveCount(0);
				await page.keyboard.press('Escape');
				await page.locator('#layout-toggle').click();
				await expect.poll(state).toEqual(expected);
			});
		});
	}
}

test.describe('a local document on a touch phone', () => {
	test.use({ viewport: { width: 320, height: 740 }, hasTouch: true });

	test('the document bar identifies the file and follows edits, saves and tab changes', async ({
		page,
	}) => {
		await openHome(page);
		const bar = page.locator('.document-commandbar');
		const name = bar.locator('#doc-title .doc-name');
		const state = bar.locator('#save-state');
		const footer = page.locator('footer.statusbar');
		const brand = page.locator('.suite-header .brand');
		await page.locator('#quick-create [data-create="docx"]').tap();
		const editor = page.locator('docx-editor .ProseMirror').first();
		await expect(editor).toBeVisible({ timeout: 60000 });
		await expect(name).toBeInViewport({ ratio: 0.99 });
		await expect(name).toHaveText('Document 1.docx');
		await expect(state).toBeInViewport({ ratio: 0.99 });
		await expect(state).toHaveText('Saved to this device');
		expect(await state.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
		const box = await bar.boundingBox();
		await editor.tap();
		await page.keyboard.insertText('Draft');
		await expect(state).toHaveText('Unsaved changes');
		await page.locator('#actions-more').tap();
		await page.locator('#actions-menu').getByRole('menuitem', { name: 'Save', exact: true }).tap();
		await expect(state).toHaveText('Saved to this device');
		await editor.tap();
		await page.keyboard.insertText('Revision');
		await expect(state).toHaveText('Unsaved changes');
		expect(await bar.boundingBox()).toEqual(box);
		await brand.tap();
		await expect(bar).toBeHidden();
		await expect(footer.locator('#status')).toBeVisible();
		await expect(footer.locator('#status')).toHaveText('Ready');
		await page.locator('#quick-create [data-create="xlsx"]').tap();
		await expect(name).toHaveText('Workbook 1.xlsx', { timeout: 60000 });
		await expect(state).toHaveText('Saved to this device');
		await page.getByRole('tab', { name: /Document 1\.docx/u }).tap();
		await expect(name).toHaveText('Document 1.docx');
		await expect(state).toHaveText('Unsaved changes');
		await page.setViewportSize({ width: 1440, height: 900 });
		await expect(name).toHaveText('Document 1.docx');
		await expect(state).toHaveText('Unsaved changes');
		await expect(state).toBeVisible();
	});
});

test.describe('a workbook inside a presentation on a touch phone', () => {
	test.use({ viewport: { width: 320, height: 550 }, hasTouch: true });

	test('the return button leaves room for formatting and document commands', async ({ page }) => {
		await openHome(page);
		await page.locator('#featured-templates [data-template-id="project-update"]').tap();
		await page.waitForURL(/#\/file\//u);
		const parent = page.url();
		const more = page.locator('#actions-more');
		await more.tap();
		await page.getByRole('menuitem', { name: 'Embedded files', exact: true }).tap();
		await page.locator('#dialog .embedded-file').filter({ hasText: '.xlsx' }).tap();
		const back = page.getByRole('button', { name: 'Parent document' });
		await expect(page.locator('#doc-format-toggle')).toBeVisible();
		for (const button of [back, more, page.locator('#focus-toggle')])
			await expect(button).toBeInViewport({ ratio: 0.99 });
		await more.tap();
		await expect(page.locator('#actions-menu')).toBeInViewport({ ratio: 0.99 });
		await page.keyboard.press('Escape');
		await back.tap();
		await expect(page).toHaveURL(parent);
	});
});
