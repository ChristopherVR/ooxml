import { expect, test } from '@playwright/test';
import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { dialogByHeading, newDocument, reveal } from './helpers';

test.use({ viewport: { width: 1600, height: 900 } });

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: creates a worksheet object and stores its edits as undo steps`, async ({
		page,
	}) => {
		await page.addInitScript(takeEmbeddedFiles);
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const cells = async () =>
			embeddedCells(
				await editor.evaluate(async (node) =>
					Array.from(
						await (node as HTMLElement & { saveBytes(): Promise<Uint8Array> }).saveBytes(),
					),
				),
			);
		await editor.locator('.ProseMirror').click();
		await editor.getByRole('tab', { name: 'Insert', exact: true }).click();
		const command = editor.getByRole('button', { name: 'Object', exact: true });
		await reveal(editor, command);
		await command.click();
		const dialog = dialogByHeading(editor, 'Object');
		await dialog.getByLabel('Object type').selectOption({ label: 'Excel Worksheet' });
		await dialog.getByRole('button', { name: 'Insert', exact: true }).click();

		// The new object opens at once.
		const opened = [{ fileName: 'Excel Worksheet.xlsx', editable: true }];
		await expect.poll(() => page.evaluate(openedFiles)).toEqual(opened);
		const picture = editor.locator('.ProseMirror img[alt="Excel Worksheet"]');
		await expect(picture).toBeVisible();
		expect(await cells()).toEqual(['']);

		const empty = await page.evaluate(lastOpenedFile);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Hello'));
		await expect(picture).toBeVisible();
		expect(await cells()).toEqual(['Hello']);
		await editor.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(cells).toEqual(['']);
		await editor.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(cells).toEqual(['Hello']);

		await picture.click({ button: 'right' });
		await page.getByRole('menuitem', { name: 'Edit Object' }).click();
		await expect.poll(() => page.evaluate(openedFiles)).toEqual([...opened, ...opened]);
	});
}
