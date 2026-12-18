import { test, expect } from '@playwright/test';
import { createVsdxFixture } from './fixture.mjs';
import { downloadCopy } from './ribbon';
import { openDemo } from './demo-page';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: inserts a page through the worker, restores history and reopens the saved package`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1440, height: 900 });
		await openDemo(
			page,
			framework === 'vanilla' ? '/demo/?sample=1' : `/demo-${framework}/?sample=1`,
		);
		const viewer = page.locator('visio-viewer');
		const tabs = viewer.locator('.page-tabs');
		// The sample is a real package, so its pages can be inserted too.
		await expect(tabs.getByRole('button', { name: 'Insert Page', exact: true })).toBeEnabled();
		await page.locator('#file').setInputFiles({
			name: 'pages.vsdx',
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: await createVsdxFixture('Original page shape'),
		});
		await expect(page.locator('#file-name')).toHaveText('pages.vsdx');
		await expect(viewer.locator('svg.paper text')).toContainText('Original page shape');
		await tabs.getByRole('button', { name: 'Insert Page', exact: true }).click();
		await expect(tabs.getByRole('tab')).toHaveCount(2);
		await expect(tabs.getByRole('tab', { name: 'Page-2', exact: true })).toHaveAttribute(
			'aria-selected',
			'true',
		);
		await expect(viewer.locator('[data-shape-id]')).toHaveCount(0);
		await viewer.locator('.qat [data-command="undo"]').click();
		await expect(tabs.getByRole('tab')).toHaveCount(1);
		await expect(viewer.locator('svg.paper text')).toContainText('Original page shape');
		await viewer.locator('.qat [data-command="redo"]').click();
		await expect(tabs.getByRole('tab')).toHaveCount(2);
		await tabs.getByRole('tab', { name: 'Page-2', exact: true }).click();
		await viewer
			.locator('[data-menu="all-pages"]')
			.getByRole('button', { name: 'All', exact: true })
			.click();
		await viewer.locator('office-ui-menu-item[command="reorder-pages"]').click();
		const dialog = viewer.locator('.page-order-dialog');
		await expect(dialog.getByRole('listbox', { name: 'Page order' })).toHaveValue('2');
		await dialog.getByRole('button', { name: 'Move Up', exact: true }).click();
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Page-2');
		await expect(tabs.getByRole('tab').first()).toHaveAttribute('aria-selected', 'true');
		await viewer.locator('.qat [data-command="undo"]').click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Imported page');
		await expect(tabs.getByRole('tab').last()).toHaveAttribute('aria-selected', 'true');
		await viewer.locator('.qat [data-command="redo"]').click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Page-2');
		await viewer
			.locator('[data-menu="all-pages"]')
			.getByRole('button', { name: 'All', exact: true })
			.click();
		await viewer.locator('office-ui-menu-item[command="rename-page"]').click();
		const renameDialog = viewer.locator('.page-rename-dialog');
		await renameDialog.getByRole('textbox', { name: 'Page name' }).fill('Renamed & Page');
		await renameDialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Renamed & Page');
		await viewer.locator('.qat [data-command="undo"]').click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Page-2');
		await viewer.locator('.qat [data-command="redo"]').click();
		await expect(tabs.getByRole('tab').first()).toHaveText('Renamed & Page');
		await tabs.getByRole('tab', { name: 'Imported page', exact: true }).click();
		await viewer
			.locator('[data-menu="all-pages"]')
			.getByRole('button', { name: 'All', exact: true })
			.click();
		await viewer.locator('office-ui-menu-item[command="delete-page"]').click();
		const deleteDialog = viewer.locator('.page-delete-dialog');
		await deleteDialog.getByRole('button', { name: 'Delete', exact: true }).click();
		await expect(tabs.getByRole('tab')).toHaveCount(1);
		await expect(tabs.getByRole('tab').first()).toHaveText('Renamed & Page');
		await viewer.locator('.qat [data-command="undo"]').click();
		await expect(tabs.getByRole('tab')).toHaveCount(2);
		await viewer.locator('.qat [data-command="redo"]').click();
		await expect(tabs.getByRole('tab')).toHaveCount(1);
		const downloadButton = await downloadCopy(viewer);
		const pending = page.waitForEvent('download');
		await downloadButton.click();
		const stream = await (await pending).createReadStream();
		const chunks: Buffer[] = [];
		for await (const chunk of stream!) chunks.push(Buffer.from(chunk));
		await page.locator('#file').setInputFiles({
			name: 'reopened-pages.vsdx',
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: Buffer.concat(chunks),
		});
		await expect(page.locator('#file-name')).toHaveText('reopened-pages.vsdx');
		await expect(tabs.getByRole('tab', { name: 'Renamed & Page', exact: true })).toHaveCount(1);
		await expect(tabs.getByRole('tab')).toHaveCount(1);
	});
}

test('deletes the only Visio page from its tab menu and can undo or keep the blank replacement', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1440, height: 900 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const tabs = viewer.locator('.page-tabs');
	const tab = tabs.getByRole('tab');
	const paper = viewer.locator('svg.paper');
	await page.locator('#file').setInputFiles({
		name: 'one-page.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: await createVsdxFixture('Single-page original'),
	});
	await expect(paper.locator('text').filter({ hasText: 'Single-page original' })).toHaveCount(1);
	await expect(tab).toHaveCount(1);
	const menu = viewer.locator('[data-context-menu="page-tab"]');
	const remove = menu.locator('[command="tab-delete-page"]');
	const confirm = viewer.locator('.page-delete-dialog');
	await tab.click({ button: 'right' });
	await expect(remove).not.toHaveAttribute('disabled');
	await remove.click();
	await expect(confirm).toContainText('A blank page remains');
	await confirm.getByRole('button', { name: 'Cancel', exact: true }).click();
	await expect(paper.locator('text').filter({ hasText: 'Single-page original' })).toHaveCount(1);
	await tab.press('Shift+F10');
	await remove.click();
	await confirm.getByRole('button', { name: 'Delete', exact: true }).click();
	await expect(tab).toHaveText('Page-2');
	await expect(paper.locator('text')).toHaveCount(0);
	await viewer.locator('.qat [data-command="undo"]').click();
	await expect(tab).toHaveText('Imported page');
	await expect(paper.locator('text').filter({ hasText: 'Single-page original' })).toHaveCount(1);
	await viewer.locator('.qat [data-command="redo"]').click();
	await expect(tab).toHaveText('Page-2');
	const pending = page.waitForEvent('download');
	await (await downloadCopy(viewer)).click();
	const stream = await (await pending).createReadStream();
	const chunks: Buffer[] = [];
	for await (const chunk of stream!) chunks.push(Buffer.from(chunk));
	await page.locator('#file').setInputFiles({
		name: 'blank-replacement.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: Buffer.concat(chunks),
	});
	await expect(page.locator('#file-name')).toHaveText('blank-replacement.vsdx');
	await expect(tab).toHaveText('Page-2');
	await expect(paper.locator('text')).toHaveCount(0);
});
