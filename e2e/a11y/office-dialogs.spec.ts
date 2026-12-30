import type { Page } from '@playwright/test';
import { expect, openDocument, openHome, test } from './support/suite';

// The delayed conversion test must intercept the module request before a cache can serve it.
test.use({ serviceWorkers: 'block' });

const file = 'Accessible report.docx';
async function actions(page: Page) {
	await page.getByRole('button', { name: 'File actions: ' + file }).click();
}

async function removal(page: Page) {
	await page.getByRole('menuitem', { name: /^Remove from workspace/u }).click();
	const dialog = page.getByRole('dialog', { name: 'Remove file' });
	await expect(dialog).toBeVisible();
	return dialog.getByRole('button', { name: 'Remove from workspace', exact: true });
}

test('removal cannot delete a revision saved in another window during confirmation', async ({
	page,
	context,
}) => {
	const other = await context.newPage();
	await openDocument(other, 'docx');
	await openHome(page);
	await actions(page);
	const confirm = await removal(page);
	await other.locator('docx-editor .ProseMirror').first().focus();
	await other.keyboard.type('Approved in another window.');
	await other.keyboard.press('Control+s');
	await expect(other.locator('#status')).toHaveText('Saved to this device');
	await other.close();
	await confirm.click();
	await expect(page.locator('#dialog [role=alert]')).toContainText('file changed');
	await expect(page.locator('.file-undo')).toHaveCount(0);
	await page.keyboard.press('Escape');
	await page.reload();
	await page.locator('#files [data-open]').filter({ hasText: file }).click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText(
		'Approved in another window.',
	);
});

test('Undo removal restores the local edits saved during confirmation', async ({ page }) => {
	await openDocument(page, 'docx');
	const editor = page.locator('docx-editor .ProseMirror').first();
	await editor.focus();
	await page.keyboard.type('Keep this draft.');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await expect(tab).toContainText('•');
	await tab.click({ button: 'right' });
	await (await removal(page)).click();
	await page.getByRole('button', { name: 'Undo removal' }).click();
	await page.locator('#files [data-open]').filter({ hasText: file }).click();
	await expect(editor).toContainText('Keep this draft.');
});

test('canceling project deletion keeps the draft name, selection and filter', async ({ page }) => {
	await openDocument(page, 'docx');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#rail [data-library=project]').click();
	const field = page.getByRole('textbox', { name: 'Project name' });
	await field.fill('Original');
	await field.press('Enter');
	await page.locator('#project-manage').click();
	await field.fill('Draft');
	const member = page.getByRole('checkbox', { name: file });
	await member.check();
	const filter = page.getByRole('searchbox', { name: 'Filter project files' });
	await filter.fill('report');
	const remove = page.getByRole('button', { name: 'Delete project' });
	await remove.click();
	await page.getByRole('button', { name: 'Cancel' }).click();
	await expect(remove).toBeFocused();
	await remove.press('Enter');
	await expect(page.getByRole('dialog', { name: 'Delete project' })).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(field).toHaveValue('Draft');
	await expect(member).toBeChecked();
	await expect(filter).toHaveValue('report');
	await expect(remove).toBeFocused();
	await page.getByRole('button', { name: 'Save changes' }).click();
	await expect(page.locator('#home-title')).toHaveText('Draft');
	await expect(page.locator('#files strong')).toHaveText(file);
});

test('a conversion finishing during a rename waits its turn, including a second drop', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	await page.locator('#tabs [data-home]').click();
	const conversion = '**/suite-assets/convert-import-*.js';
	let resume!: () => void;
	const paused = new Promise<void>((resolve) => {
		resume = resolve;
	});
	await page.route(conversion, async (route) => {
		await paused;
		await route.continue();
	});
	const requested = page.waitForRequest(conversion);
	await page.locator('#file-input').setInputFiles({
		name: 'First.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Item,Quantity\nBags,5'),
	});
	await requested;
	await actions(page);
	await page.getByRole('menuitem', { name: 'Rename' }).click();
	const field = page.getByRole('textbox', { name: 'File name' });
	await field.fill('Renamed.docx');
	const transfer = await page.evaluateHandle(() => {
		const files = new DataTransfer();
		files.items.add(new File(['Item,Quantity\nTools,3'], 'Second.csv', { type: 'text/csv' }));
		return files;
	});
	await page.locator('#dialog').dispatchEvent('drop', { dataTransfer: transfer });
	// The converter listens for dialog closure once it has prepared the copy. Wait for
	// that point so a fast rename cannot finish before the collision being tested.
	await page.evaluate(() => {
		const dialog: EventTarget = document.getElementById('dialog')!;
		const listen = dialog.addEventListener;
		dialog.addEventListener = function (type, ...args) {
			listen.call(this, type, ...args);
			if (type === 'close') {
				dialog.addEventListener = listen;
				document.documentElement.dataset.conversion = 'ready';
			}
		};
	});
	resume();
	await expect(page.locator('html')).toHaveAttribute('data-conversion', 'ready');
	await expect(field).toHaveValue('Renamed.docx');
	await field.press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Convert Excel file' });
	await expect(dialog).toContainText('First.xlsx');
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(dialog).toContainText('Second.xlsx');
	await dialog.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.getByRole('tab', { name: 'Second.xlsx' })).toBeVisible();
	await page.locator('#tabs [data-home]').click();
	await expect(page.locator('#files strong')).toHaveText(['Second.xlsx', 'Renamed.docx']);
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('a context menu requested on a button press stays open on release for the keyboard', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const tab = page.getByRole('tab', { name: /Accessible report\.docx/u });
	await tab.focus();
	// Reproduce press-first dispatch even where the platform normally sends it on release.
	await tab.evaluate((element) => {
		element.dispatchEvent(
			new MouseEvent('contextmenu', {
				bubbles: true,
				cancelable: true,
				button: 2,
				buttons: 2,
			}),
		);
	});
	const menu = page.locator('.workspace-context-menu');
	await expect(menu).toHaveCount(0);
	await tab.dispatchEvent('pointerup', { button: 2, buttons: 0, pointerType: 'mouse' });
	await expect(page.getByRole('menuitem', { name: 'Close', exact: true })).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(menu).toHaveCount(0);
	await expect(tab).toBeFocused();
});
