import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { openDemo } from './demo-page';
import { downloadCopy } from './ribbon';

test('page context setup shares cancel, edit history and exported reopen', async ({ page }) => {
	await page.setViewportSize({ width: 1500, height: 950 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="new"]').click();
	await viewer.locator('[data-backstage-action="new-blank"]').click();
	const paper = viewer.locator('svg.paper');
	await expect(paper).toBeVisible();
	const dialog = viewer.locator('.page-setup-dialog');
	const tabs = viewer.locator('.page-tabs');
	const open = async () => {
		await paper.click({ button: 'right', position: { x: 30, y: 30 } });
		const menu = viewer.locator('[data-context-menu="page"]');
		await expect(menu).toBeVisible();
		const item = menu.locator('[command="ctx-page-setup"]');
		await expect(item).not.toHaveAttribute('data-unsupported', '');
		await item.click();
		await expect(dialog).toBeVisible();
		await expect(menu).toBeHidden();
	};
	await open();
	await expect(dialog.getByRole('tab', { name: 'Print Setup', exact: true })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await dialog.getByRole('tab', { name: 'Page Properties' }).click();
	await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Cancelled name');
	await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(tabs.getByRole('tab').first()).toHaveText('Page-1');
	await open();
	await dialog.getByRole('tab', { name: 'Page Properties' }).click();
	await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Context plan');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(tabs.getByRole('tab').first()).toHaveText('Context plan');
	await viewer.locator('.qat [data-command="undo"]').click();
	await expect(tabs.getByRole('tab').first()).toHaveText('Page-1');
	await viewer.locator('.qat [data-command="redo"]').click();
	await expect(tabs.getByRole('tab').first()).toHaveText('Context plan');
	const oldPaper = await paper.elementHandle();
	const pending = page.waitForEvent('download');
	await (await downloadCopy(viewer)).click();
	const stream = await (await pending).createReadStream();
	const chunks: Buffer[] = [];
	for await (const chunk of stream!) chunks.push(Buffer.from(chunk));
	await page.locator('#file').setInputFiles({
		name: 'context-plan.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: Buffer.concat(chunks),
	});
	await expect(page.locator('#file-name')).toHaveText('context-plan.vsdx');
	await expect.poll(() => oldPaper!.evaluate((node) => node.isConnected)).toBe(false);
	await expect(tabs.getByRole('tab').first()).toHaveText('Context plan');
	await open();
	await dialog.getByRole('tab', { name: 'Page Properties' }).click();
	await expect(dialog.getByRole('textbox', { name: 'Name', exact: true })).toHaveValue(
		'Context plan',
	);
	await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
});

test('Reorder Pages moves foreground pages without moving the background', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 950 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="new"]').click();
	await viewer.locator('[data-backstage-action="new-blank"]').click();
	const tabs = viewer.locator('.page-tabs');
	const tab = (name: string) => tabs.getByRole('tab', { name, exact: true });
	const pageOrder = () => tabs.getByRole('tab').allTextContents();
	const first = 'Page-1';
	const second = 'Page-2';
	const background = 'VBackground-1';
	await expect(tab(first)).toBeVisible();
	await tabs.getByRole('button', { name: 'Insert Page', exact: true }).click();
	await expect(tab(second)).toHaveAttribute('aria-selected', 'true');
	await viewer.getByRole('tab', { name: 'Design', exact: true }).click();
	await viewer.locator('office-ui-gallery[command="backgrounds"] .trigger').click();
	await viewer.locator('[data-gallery-popup="backgrounds"] [data-gallery-item="band"]').click();
	await expect.poll(pageOrder).toEqual([first, second, background]);

	await tab(second).click({ button: 'right' });
	await viewer.locator('[data-context-menu="page-tab"] [command="tab-reorder-pages"]').click();
	const dialog = viewer.locator('.page-order-dialog');
	const list = dialog.getByRole('listbox', { name: 'Page order', exact: true });
	const up = dialog.getByRole('button', { name: 'Move Up', exact: true });
	const down = dialog.getByRole('button', { name: 'Move Down', exact: true });
	await expect(up).toBeEnabled();
	await expect(down).toBeDisabled();
	await list.selectOption({ label: background });
	await expect(up).toBeDisabled();
	await expect(down).toBeDisabled();
	await list.selectOption({ label: second });
	await up.click();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect.poll(pageOrder).toEqual([second, first, background]);
	await expect(tab(second)).toHaveAttribute('aria-selected', 'true');
	await expect(viewer.locator('svg.paper [data-shape-name="Background Band"]')).toBeAttached();

	await viewer.locator('.qat [data-command="undo"]').click();
	await expect.poll(pageOrder).toEqual([first, second, background]);
	await viewer.locator('.qat [data-command="redo"]').click();
	await expect.poll(pageOrder).toEqual([second, first, background]);

	const pending = page.waitForEvent('download');
	await (await downloadCopy(viewer)).click();
	const path = await (await pending).path();
	if (!path) throw new Error('Missing saved VSDX.');
	await page.locator('#file').setInputFiles({
		name: 'foreground-order.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: await readFile(path),
	});
	await expect(page.locator('#file-name')).toHaveText('foreground-order.vsdx');
	await expect.poll(pageOrder).toEqual([second, first, background]);
	await tab(second).click();
	await expect(viewer.locator('svg.paper [data-shape-name="Background Band"]')).toBeAttached();
});
