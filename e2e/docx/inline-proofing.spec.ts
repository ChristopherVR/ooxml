import { expect, test, type Locator } from '@playwright/test';

// `?proofing=1` gives the demo a small sample service and a paragraph with mistakes it knows.
const marks = (editor: Locator, kind: 'spelling' | 'grammar') =>
	editor.locator(`.ProseMirror .dve-${kind}-mark`);

test('marks findings, and applies a suggestion from the keyboard as one undo step', async ({
	page,
}) => {
	await page.goto('/?sample=1&proofing=1');
	const editor = page.locator('docx-editor');
	await expect(marks(editor, 'spelling')).toHaveText(['recieve', 'teh']);
	await expect(marks(editor, 'grammar')).toHaveText(['She go', 'the the', 'could of']);
	await expect(editor.locator('.ProseMirror').first()).toHaveAttribute('spellcheck', 'false');

	await editor.locator('.ProseMirror').first().focus();
	await page.keyboard.press('Alt+F7');
	const receive = editor.getByRole('menuitem', { name: 'receive', exact: true });
	await expect(receive).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(marks(editor, 'spelling')).toHaveText(['teh']);
	await page.keyboard.press('Control+z');
	await expect(marks(editor, 'spelling')).toHaveText(['recieve', 'teh']);
});

test('ignores a word everywhere and shows no marks in print', async ({ page }) => {
	await page.goto('/?sample=1&proofing=1');
	const editor = page.locator('docx-editor');
	await expect(marks(editor, 'spelling')).toHaveText(['recieve', 'teh']);
	await marks(editor, 'spelling').filter({ hasText: 'teh' }).click({ button: 'right' });
	await editor.getByRole('menuitem', { name: 'Ignore All' }).click();
	await expect(marks(editor, 'spelling')).toHaveText(['recieve']);
	await page.emulateMedia({ media: 'print' });
	await expect(marks(editor, 'spelling')).toHaveCSS('text-decoration-line', 'none');
});

test('leaves the browser checker on without a service', async ({ page }) => {
	await page.goto('/?sample=1');
	const editor = page.locator('docx-editor');
	await expect(editor.locator('.ProseMirror').first()).toHaveAttribute('spellcheck', 'true');
	await expect(marks(editor, 'spelling')).toHaveCount(0);
});

test('keeps the marks under their words when Print Layout is zoomed', async ({ page }) => {
	await page.goto('/?sample=1&proofing=1');
	const editor = page.locator('docx-editor');
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const mark = editor.locator('.dve-print-spelling-mark').first();
	await expect(mark).toBeVisible();
	/** How far the mark starts from the sheet it is drawn over, in the sheet's own size. */
	const place = async () => {
		const [box, sheet] = await Promise.all([
			mark.boundingBox(),
			editor.locator('.dve-print-page').first().boundingBox(),
		]);
		// Marks and pages are drawn anew by a zoom, and are briefly not there.
		return box && sheet ? (box.x - sheet.x) / sheet.width : Number.NaN;
	};
	const before = await place();
	await editor.getByRole('button', { name: 'Zoom in', exact: true }).click();
	await expect.poll(async () => Math.abs((await place()) - before)).toBeLessThan(0.005);
});
