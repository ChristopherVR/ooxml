import { expect, openHome, test } from './support/suite';

for (const [kind, filename] of [
	['docx', 'Document 1.docx'],
	['xlsx', 'Workbook 1.xlsx'],
] as const) {
	test(`dragging the ${kind.toUpperCase()} tab into Search inserts just its filename`, async ({
		page,
	}) => {
		await openHome(page);
		await page.locator(`#create-row [data-create="${kind}"]`).click();
		const tab = page.locator('#tabs .file-tab').filter({ hasText: filename });
		await expect(tab).toBeVisible();
		await page.locator('#tabs [data-home]').click();
		const target = page.getByRole('searchbox', { name: 'Search files' });
		await target.evaluate((input) => {
			input.addEventListener('drop', (e) => {
				input.dataset.droppedTab = (e as DragEvent).dataTransfer?.getData(
					'application/x-ooxml-tab',
				);
			});
		});
		await tab.locator('.tab-name').dragTo(target);
		await expect(target).toHaveValue(filename);
		await expect(target).toHaveAttribute('data-dropped-tab', (await tab.getAttribute('data-tab'))!);
	});
}

test('only a live tab drag can attach a file when the browser keeps just the filename', async ({
	page,
}) => {
	await openHome(page);
	await page.locator('#quick-create [data-create=docx]').click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toBeVisible({ timeout: 60_000 });
	await expect(page.locator('.document-loading')).toHaveCount(0);
	await page.locator('#assistant-toggle').click();
	await page.locator('#tabs [data-home]').click();
	const tab = page.locator('#tabs .file-tab').filter({ hasText: 'Document 1.docx' });
	const id = await tab.getAttribute('data-tab');
	const composer = page.locator('#assistant-chat .chat-composer');
	const attached = page.locator('#ai-scope [data-detach]');
	await expect(composer).toBeVisible();
	for (const chip of await attached.all()) await chip.click();
	await expect(attached).toHaveCount(0);

	// Dragging the same words from outside the tab strip must never resolve a file by name.
	const plain = page.locator('#home-title');
	await plain.evaluate((heading) => {
		heading.setAttribute('draggable', 'true');
		heading.addEventListener('dragstart', (event) => {
			(event as DragEvent).dataTransfer?.setData('text/plain', 'Document 1.docx');
		});
	});
	await plain.dragTo(composer);
	await expect(attached).toHaveCount(0);
	const draft = page.locator('#ai-input');
	await draft.fill('Summarize the budget.');

	// Some platforms discard non-standard types between dragstart and drop.
	await page.evaluate(() => {
		document.addEventListener(
			'dragstart',
			(event) => {
				event.dataTransfer?.clearData('application/x-ooxml-tab');
			},
			{ once: true },
		);
	});
	await tab.locator('.tab-name').dragTo(composer);
	await expect(attached).toHaveCount(1);
	await expect(attached).toHaveAttribute('data-detach', id!);
	await expect(attached).toHaveAccessibleName('Remove Document 1.docx');
	await expect(draft).toHaveValue('Summarize the budget.');
});
