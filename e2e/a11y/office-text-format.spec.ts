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
					await expect(page.getByRole('button', { name: 'Focus on the document' })).toBeInViewport({
						ratio: 0.99,
					});
				} else {
					await page.locator('#doc-undo').click();
					await expect.poll(state).toEqual({ ...expected, alignment: initial.alignment });
					await page.locator('#doc-redo').click();
					await expect.poll(state).toEqual(expected);
				}
				await page.locator('#layout-toggle').click();
				await expect(toolbar).toBeHidden();
				await page.locator('#layout-toggle').click();
				await expect.poll(state).toEqual(expected);
			});
		});
	}
}
