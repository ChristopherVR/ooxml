import { expect, test, type Page } from '@playwright/test';
import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { clickRibbonControl, editor, FRAMEWORKS, newWorkbook, startSharing } from './helpers';

test.use({ viewport: { width: 1600, height: 900 } });

const cells = async (page: Page) =>
	embeddedCells(
		await editor(page).evaluate(async (node) =>
			Array.from(await (node as HTMLElement & { saveBytes(): Promise<Uint8Array> }).saveBytes()),
		),
	);

async function insertWorksheet(page: Page) {
	const host = editor(page);
	await host.getByRole('tab', { name: 'Insert', exact: true }).click();
	// Its group is folded where the ribbon has no room for it.
	await clickRibbonControl(
		page,
		host.getByRole('button', { name: 'Object', exact: true, includeHidden: true }),
	);
	const dialog = host.locator('office-ui-dialog[open]');
	await dialog.getByLabel('Object type').selectOption({ label: 'Excel Worksheet' });
	await dialog.getByRole('button', { name: 'Insert', exact: true }).click();
}

test('a collaborator can copy the worksheet while its owner edits the original', async ({
	context,
}) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
	await context.addInitScript(takeEmbeddedFiles);
	const room = `objects-${Date.now().toString(36)}`;
	const ada = await context.newPage();
	await newWorkbook(ada, 'vanilla');
	await startSharing(ada, 'Ada', room);
	const bob = await context.newPage();
	await newWorkbook(bob, 'react');
	await startSharing(bob, 'Bob', room);

	await ada.bringToFront();
	await insertWorksheet(ada);
	await expect.poll(() => ada.evaluate(openedFiles)).toHaveLength(1);
	const original = await ada.evaluate(lastOpenedFile);
	await ada.evaluate(storeEdit, await withFirstCell(original, 'Source'));
	await expect.poll(() => cells(bob)).toEqual(['Source']);
	await bob.bringToFront();
	const picture = editor(bob).getByRole('img', { name: 'Excel Worksheet' });
	await picture.click({ force: true });
	await bob.keyboard.press('Control+c');
	await bob.keyboard.press('Control+v');
	await expect(picture).toHaveCount(2);
	await expect.poll(() => cells(ada)).toEqual(['Source', 'Source']);
	await ada.evaluate(storeEdit, await withFirstCell(original, 'Edited'));
	await expect.poll(async () => (await cells(bob)).sort()).toEqual(['Edited', 'Source']);
	await bob.keyboard.press('Control+z');
	await expect.poll(() => cells(ada)).toEqual(['Edited']);
	await bob.keyboard.press('Control+y');
	await expect.poll(async () => (await cells(ada)).sort()).toEqual(['Edited', 'Source']);
	expect(await bob.evaluate(openedFiles)).toEqual([]);
});

for (const framework of FRAMEWORKS) {
	test(`${framework}: creates, edits and copies an embedded worksheet in separate undo steps`, async ({
		page,
	}) => {
		await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
		await page.addInitScript(takeEmbeddedFiles);
		await newWorkbook(page, framework);
		const host = editor(page);
		await insertWorksheet(page);
		// The new object opens at once.
		const opened = [{ fileName: 'Excel Worksheet.xlsx', editable: true }];
		await expect.poll(() => page.evaluate(openedFiles)).toEqual(opened);
		const picture = host.getByRole('img', { name: 'Excel Worksheet' });
		await expect(picture).toBeVisible();
		expect(await cells(page)).toEqual(['']);

		const empty = await page.evaluate(lastOpenedFile);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Hello'));
		await expect(picture).toBeVisible();
		expect(await cells(page)).toEqual(['Hello']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['']);
		await host.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello']);

		await picture.dblclick({ force: true });
		await expect.poll(() => page.evaluate(openedFiles)).toEqual([...opened, ...opened]);

		// A copy has its own package, even while the host is editing the original.
		await page.keyboard.press('Control+c');
		await page.keyboard.press('Control+v');
		await expect(picture).toHaveCount(2);
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
		expect(await page.evaluate(openedFiles)).toEqual([...opened, ...opened]);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Original'));
		await expect.poll(async () => (await cells(page)).sort()).toEqual(['Hello', 'Original']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello']);
		await host.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
	});
}
