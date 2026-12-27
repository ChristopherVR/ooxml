import { expect, test } from '@playwright/test';
import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { clickRibbonControl, editor, FRAMEWORKS, newWorkbook } from './helpers';

test.use({ viewport: { width: 1600, height: 900 } });

for (const framework of FRAMEWORKS) {
	test(`${framework}: creates a worksheet object and stores its edits as undo steps`, async ({
		page,
	}) => {
		await page.addInitScript(takeEmbeddedFiles);
		await newWorkbook(page, framework);
		const host = editor(page);
		const cells = async () =>
			embeddedCells(
				await host.evaluate(async (node) =>
					Array.from(
						await (node as HTMLElement & { saveBytes(): Promise<Uint8Array> }).saveBytes(),
					),
				),
			);
		await host.getByRole('tab', { name: 'Insert', exact: true }).click();
		// Its group is folded where the ribbon has no room for it.
		await clickRibbonControl(
			page,
			host.getByRole('button', { name: 'Object', exact: true, includeHidden: true }),
		);
		const dialog = host.locator('office-ui-dialog[open]');
		await dialog.getByLabel('Object type').selectOption({ label: 'Excel Worksheet' });
		await dialog.getByRole('button', { name: 'Insert', exact: true }).click();

		// The new object opens at once.
		const opened = [{ fileName: 'Excel Worksheet.xlsx', editable: true }];
		await expect.poll(() => page.evaluate(openedFiles)).toEqual(opened);
		const picture = host.getByRole('img', { name: 'Excel Worksheet' });
		await expect(picture).toBeVisible();
		expect(await cells()).toEqual(['']);

		const empty = await page.evaluate(lastOpenedFile);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Hello'));
		await expect(picture).toBeVisible();
		expect(await cells()).toEqual(['Hello']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(cells).toEqual(['']);
		await host.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(cells).toEqual(['Hello']);

		await picture.dblclick({ force: true });
		await expect.poll(() => page.evaluate(openedFiles)).toEqual([...opened, ...opened]);
	});
}
